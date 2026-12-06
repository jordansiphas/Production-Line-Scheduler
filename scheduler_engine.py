"""Line Scheduling & Training Optimization Engine."""

from collections import Counter
import datetime
import io
import json
import os
import numpy as np
import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
from scipy.optimize import linear_sum_assignment

DATA_DIR = "data"
STATIONS_FILE = os.path.join(DATA_DIR, "stations.json")
CREW_FILE = os.path.join(DATA_DIR, "crew.json")
HISTORY_FILE = os.path.join(DATA_DIR, "history.json")
SETTINGS_FILE = os.path.join(DATA_DIR, "settings.json")
CURRENT_SCHEDULE_FILE = os.path.join(DATA_DIR, "current_schedule.json")
SAVED_SCHEDULES_FILE = os.path.join(DATA_DIR, "saved_schedules.json")


def find_template_file(preferred_name="template.xlsx"):
    """Locate an existing Excel template file if available."""
    if preferred_name and os.path.exists(preferred_name):
        return preferred_name
    for f in os.listdir("."):
        if f.endswith(".xlsx") and not f.startswith("~$") and not f.startswith("Schedule_"):
            return f
    return None


# ---------------------------------------------------------------------------
# STYLING PALETTE & CONSTANTS
# ---------------------------------------------------------------------------
NAVY_PRIMARY = "1B365D"
STEEL_SUBHEADER = "D9E1F2"
STATION_BG = "E7ECF2"
STATION_TEXT = "1B365D"
OPERATOR_BG = "FFFFFF"
LEAD_BG = "FEF3C7"
LEAD_TEXT = "92400E"
LEAD_BORDER_COLOR = "F59E0B"
TRAINING_BG = "E0E7FF"
TRAINING_TEXT = "3730A3"
TRAINING_BORDER_COLOR = "6366F1"
SURPLUS_BG = "ECFDF5"
SURPLUS_TEXT = "065F46"
SURPLUS_BORDER_COLOR = "34D399"
ABSENT_BG = "FEE2E2"
ABSENT_TEXT = "991B1B"
ABSENT_BORDER_COLOR = "FCA5A5"
MUTED_BG = "F3F4F6"
DASH_TEXT = "9CA3AF"
DIVIDER_BG = "F3F4F6"

FONT_MAIN_HEADER = Font(name="Arial", size=30, bold=True, color="FFFFFF")
FONT_SUBHEADER = Font(name="Arial", size=18, bold=True, color="1B365D")
FONT_STATION = Font(name="Arial", size=26, bold=True, color=STATION_TEXT)
FONT_OPERATOR = Font(name="Arial", size=30, bold=True, color="111111")
FONT_LEAD = Font(name="Arial", size=30, bold=True, color=LEAD_TEXT)
FONT_TRAINING = Font(name="Arial", size=22, bold=True, color=TRAINING_TEXT)
FONT_SURPLUS = Font(name="Arial", size=22, bold=True, color=SURPLUS_TEXT)
FONT_ABSENT = Font(name="Arial", size=30, bold=True, color=ABSENT_TEXT)
FONT_MUTED = Font(name="Arial", size=20, bold=True, color=DASH_TEXT)
FONT_SECTION = Font(name="Arial", size=18, bold=True, color="1B365D")

FILL_MAIN_HEADER = PatternFill(start_color=NAVY_PRIMARY, end_color=NAVY_PRIMARY, fill_type="solid")
FILL_SUBHEADER = PatternFill(start_color=STEEL_SUBHEADER, end_color=STEEL_SUBHEADER, fill_type="solid")
FILL_STATION = PatternFill(start_color=STATION_BG, end_color=STATION_BG, fill_type="solid")
FILL_OPERATOR = PatternFill(start_color=OPERATOR_BG, end_color=OPERATOR_BG, fill_type="solid")
FILL_LEAD = PatternFill(start_color=LEAD_BG, end_color=LEAD_BG, fill_type="solid")
FILL_TRAINING = PatternFill(start_color=TRAINING_BG, end_color=TRAINING_BG, fill_type="solid")
FILL_SURPLUS = PatternFill(start_color=SURPLUS_BG, end_color=SURPLUS_BG, fill_type="solid")
FILL_ABSENT = PatternFill(start_color=ABSENT_BG, end_color=ABSENT_BG, fill_type="solid")
FILL_MUTED = PatternFill(start_color=MUTED_BG, end_color=MUTED_BG, fill_type="solid")
FILL_DIVIDER = PatternFill(start_color=DIVIDER_BG, end_color=DIVIDER_BG, fill_type="solid")
NO_FILL = PatternFill(fill_type=None)

BORDER_THIN = Border(
    left=Side(style="thin", color="D1D5DB"),
    right=Side(style="thin", color="D1D5DB"),
    top=Side(style="thin", color="D1D5DB"),
    bottom=Side(style="thin", color="D1D5DB"),
)
BORDER_LEAD = Border(
    left=Side(style="medium", color=LEAD_BORDER_COLOR),
    right=Side(style="medium", color=LEAD_BORDER_COLOR),
    top=Side(style="medium", color=LEAD_BORDER_COLOR),
    bottom=Side(style="medium", color=LEAD_BORDER_COLOR),
)
BORDER_TRAINING = Border(
    left=Side(style="medium", color=TRAINING_BORDER_COLOR),
    right=Side(style="medium", color=TRAINING_BORDER_COLOR),
    top=Side(style="medium", color=TRAINING_BORDER_COLOR),
    bottom=Side(style="medium", color=TRAINING_BORDER_COLOR),
)
BORDER_SURPLUS = Border(
    left=Side(style="medium", color=SURPLUS_BORDER_COLOR),
    right=Side(style="medium", color=SURPLUS_BORDER_COLOR),
    top=Side(style="medium", color=SURPLUS_BORDER_COLOR),
    bottom=Side(style="medium", color=SURPLUS_BORDER_COLOR),
)
BORDER_ABSENT = Border(
    left=Side(style="medium", color=ABSENT_BORDER_COLOR),
    right=Side(style="medium", color=ABSENT_BORDER_COLOR),
    top=Side(style="medium", color=ABSENT_BORDER_COLOR),
    bottom=Side(style="medium", color=ABSENT_BORDER_COLOR),
)

ALIGN_CENTER = Alignment(horizontal="center", vertical="center")

INELIGIBLE_COST = 50_000_000
UNCERTIFIED_LEAD_EMERGENCY_COST = 2_000_000
LOCKED_IN_COST = -500_000
LEAD_LINE_COST = 200_000
SAME_STATION_PENALTY = 100_000
MIRROR_STATION_PENALTY = 25_000
EXEMPT_LEAD_PENALTY = 15_000
HEAVY_FATIGUE_PENALTY = 5_000
LEAD_REPEAT_SHIFT_PENALTY = 2_000


# ---------------------------------------------------------------------------
# CELL UTILITIES
# ---------------------------------------------------------------------------
def find_merged_parent(ws, row, col):
    """Retrieve the top-left cell representing a merged range."""
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
            return ws.cell(row=rng.min_row, column=rng.min_col)
    return None


def safe_write_cell(
    ws,
    row,
    col,
    val=None,
    font=FONT_OPERATOR,
    alignment=ALIGN_CENTER,
    border=BORDER_THIN,
    fill=FILL_OPERATOR,
):
    """Safely apply styles and values across standard and merged cells."""
    cell = ws.cell(row=row, column=col)
    target = find_merged_parent(ws, row, col) if isinstance(cell, MergedCell) else cell

    if target is not None and val is not None:
        target.value = val if val != "" else None
        if font:
            target.font = font
        if alignment:
            target.alignment = alignment

    if border is not None:
        cell.border = border
    if fill is not None:
        cell.fill = fill
    return target if target else cell


def safe_clear_cell(ws, row, col):
    """Clear cell contents, borders, and fills safely."""
    cell = ws.cell(row=row, column=col)
    if isinstance(cell, MergedCell):
        parent = find_merged_parent(ws, row, col)
        if parent and (parent.row, parent.column) == (row, col):
            parent.value = None
            parent.border = None
            parent.fill = NO_FILL
    else:
        cell.value = None
        cell.border = None
        cell.fill = NO_FILL


# ---------------------------------------------------------------------------
# STORAGE & CONFIGURATION
# ---------------------------------------------------------------------------
def _load_json(filepath, default_factory):
    if os.path.exists(filepath):
        try:
            with open(filepath, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return default_factory()


def _save_json(filepath, data):
    os.makedirs(os.path.dirname(filepath), exist_ok=True)
    with open(filepath, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2)


def init_storage(master_excel_path=None):
    """Initialize local JSON store and import Excel roster template if present."""
    os.makedirs(DATA_DIR, exist_ok=True)
    excel_path = master_excel_path or find_template_file()

    if not os.path.exists(STATIONS_FILE):
        stations_config = [
            {"label": "Station 1", "left": "ST1_L", "right": "ST1_R", "priority": "high", "row": 3},
            {"label": "Station 2", "left": "ST2_L", "right": "ST2_R", "priority": "standard", "row": 4},
            {"label": "Station 3", "left": "ST3", "right": None, "priority": "low", "row": 5},
        ]
        _save_json(STATIONS_FILE, stations_config)

    if not os.path.exists(CREW_FILE):
        crew_records = []
        if excel_path and os.path.exists(excel_path):
            try:
                raw_matrix = pd.read_excel(excel_path, sheet_name=0)
                name_col = raw_matrix.columns[0]
                crew_df = raw_matrix.dropna(subset=[name_col]).copy()
                skill_cols = [
                    str(c).strip()
                    for c in crew_df.columns[1:]
                    if not str(c).startswith("Unnamed") and str(c).lower() != "role"
                ]

                for _, row in crew_df.iterrows():
                    full_name = str(row[name_col]).strip()
                    if not full_name:
                        continue
                    parts = full_name.split(maxsplit=1)
                    first_name = parts[0]
                    last_name = parts[1] if len(parts) > 1 else ""
                    role = str(row.get("Role", "operator")).strip().lower()
                    if role not in ("operator", "team_lead"):
                        role = "operator"

                    skills = {
                        str(col): int(row[col])
                        for col in skill_cols
                        if pd.notna(row.get(col)) and int(row[col]) >= 2
                    }

                    crew_records.append({
                        "first_name": first_name,
                        "last_name": last_name,
                        "role": role,
                        "skills": skills,
                    })
            except Exception:
                crew_records = []

        _save_json(CREW_FILE, crew_records)

    if not os.path.exists(HISTORY_FILE):
        _save_json(HISTORY_FILE, {})

    if not os.path.exists(SETTINGS_FILE):
        default_settings = {
            "station_locks": [],
            "station_restrictions": [],
            "exempt_leads": [],
            "training_pairs": [],
            "heavy_stations": [],
            "enforce_ergonomic_rotation": True,
            "max_retries": 5,
            "excel_export_mode": "auto",
        }
        _save_json(SETTINGS_FILE, default_settings)


def load_stations():
    return _load_json(STATIONS_FILE, list)


def save_stations(stations_data):
    _save_json(STATIONS_FILE, stations_data)


def load_crew():
    return _load_json(CREW_FILE, list)


def save_crew(crew_data):
    _save_json(CREW_FILE, crew_data)


def load_history():
    return _load_json(HISTORY_FILE, dict)


def save_history(history_data):
    _save_json(HISTORY_FILE, history_data)


def load_settings():
    return _load_json(SETTINGS_FILE, dict)


def save_settings(settings_data):
    _save_json(SETTINGS_FILE, settings_data)


def load_saved_schedules():
    return _load_json(SAVED_SCHEDULES_FILE, dict)


def load_current_schedule():
    return _load_json(CURRENT_SCHEDULE_FILE, lambda: None)


# ---------------------------------------------------------------------------
# SCHEDULE ARCHIVE MANAGEMENT
# ---------------------------------------------------------------------------
def save_schedule(schedule_dict, name=None):
    """Persist active schedule entry to saved archive and disk."""
    sched_id = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    schedule_name = name.strip() if name and name.strip() else f"Shift Schedule ({sched_id})"

    n_stations = len(schedule_dict.get("active_stations", []))
    n_absent = len(schedule_dict.get("absent_workers", []))
    paired_count = sum(1 for w in schedule_dict.get("rot1", {}).values() if "/" in str(w))

    summary_parts = [f"{n_stations} Stations", f"{n_absent} Call-Off(s)"]
    if paired_count > 0:
        summary_parts.append(f"{paired_count} Paired Slot(s)")

    schedule_dict.update({
        "timestamp": sched_id,
        "save_name": schedule_name,
        "schedule_id": sched_id,
    })

    entry = {
        "id": sched_id,
        "name": schedule_name,
        "timestamp": sched_id,
        "summary": " • ".join(summary_parts),
        "data": schedule_dict,
    }

    saves = load_saved_schedules()
    saves[sched_id] = entry
    _save_json(SAVED_SCHEDULES_FILE, saves)
    _save_json(CURRENT_SCHEDULE_FILE, schedule_dict)
    return entry


def rename_saved_schedule(sched_id, new_name):
    """Update display label of a saved schedule."""
    saves = load_saved_schedules()
    if sched_id in saves and new_name and new_name.strip():
        clean_name = new_name.strip()
        saves[sched_id]["name"] = clean_name
        saves[sched_id]["data"]["save_name"] = clean_name
        _save_json(SAVED_SCHEDULES_FILE, saves)

        curr = load_current_schedule()
        if curr and curr.get("schedule_id") == sched_id:
            curr["save_name"] = clean_name
            _save_json(CURRENT_SCHEDULE_FILE, curr)
        return True
    return False


def delete_saved_schedule(sched_id):
    """Remove schedule entry from archive."""
    saves = load_saved_schedules()
    if sched_id in saves:
        del saves[sched_id]
        _save_json(SAVED_SCHEDULES_FILE, saves)
        return True
    return False


# ---------------------------------------------------------------------------
# CORE ROSTER & LAYOUT UTILITIES
# ---------------------------------------------------------------------------
def get_full_name(person):
    return f"{person.get('first_name', '')} {person.get('last_name', '')}".strip()


def get_all_station_codes(stations_cfg):
    codes = []
    for st in stations_cfg:
        if st.get("left"):
            codes.append(st["left"])
        if st.get("right"):
            codes.append(st["right"])
    return codes


def get_high_priority_codes(stations_cfg):
    """Return station codes designated as high priority (eligible for 2nd operator on surplus)."""
    codes = []
    for st in stations_cfg:
        if str(st.get("priority", "")).strip().lower() == "high":
            if st.get("left"):
                codes.append(st["left"])
            if st.get("right"):
                codes.append(st["right"])
    return codes


def build_mirror_map(stations_cfg):
    mirror = {}
    for st in stations_cfg:
        left, right = st.get("left"), st.get("right")
        if left and right:
            mirror[left] = right
            mirror[right] = left
        elif left:
            mirror[left] = None
    return mirror


def build_display_name_map(crew_list):
    first_counts = Counter(
        p.get("first_name", "").strip().lower()
        for p in crew_list
        if p.get("first_name")
    )
    display_map = {}
    collisions = set()

    for p in crew_list:
        fn = p.get("first_name", "").strip()
        ln = p.get("last_name", "").strip()
        full_name = get_full_name(p)

        if first_counts[fn.lower()] > 1:
            collisions.add(fn)
            display_map[full_name] = ln if ln else full_name
        else:
            display_map[full_name] = fn if fn else full_name

    return display_map, sorted(collisions)


def parse_station_workers(val):
    """Split a station assignment string into individual full names."""
    if not val:
        return []
    return [w.strip() for w in str(val).split("/") if w.strip()]


def _normalize_rotation(item):
    """Return a clean rotation label ('Both', 'Rotation 1', or 'Rotation 2')."""
    val = item.get("rotation")
    if val in ("Rotation 1", "Rotation 2", "Both"):
        return val
    if isinstance(val, str) and val.strip() in ("Rotation 1", "Rotation 2", "Both"):
        return val.strip()
    return "Both"


# ---------------------------------------------------------------------------
# OPTIMIZATION SOLVER
# ---------------------------------------------------------------------------
def solve_rotation(
    worker_names,
    slot_station_codes,
    crew_dict,
    history_dict,
    rotation_idx=1,
    prev_assignments=None,
    mirror_map=None,
    settings=None,
    prev_shift_leads=None,
    noise=0.5,
    num_base_slots=None,
    allow_uncertified_lead_emergency=False,
    cross_rot_blocks=None,
):
    """Assign qualified personnel to station slots via minimum-cost matching.

    When constraints or skill gaps prevent operators from staffing every base
    station, certified Team Leads step in to cover bottlenecked stations and
    pair with any remaining unrestricted operator ("Operator/TeamLead").
    `cross_rot_blocks` prevents workers pinned or paired in one rotation from
    being assigned to that same station in the opposite rotation.
    """
    if not slot_station_codes:
        return {}, [], []

    if num_base_slots is None:
        num_base_slots = len(slot_station_codes)

    base_slot_set = set(slot_station_codes[:num_base_slots])
    worker_set = set(worker_names)

    settings = settings or {}
    locks = settings.get("station_locks", [])
    restrictions = settings.get("station_restrictions", [])
    heavy_stations = set(settings.get("heavy_stations", []))
    exempt_leads = set(settings.get("exempt_leads", []))
    prev_leads = set(prev_shift_leads or [])
    ergonomics_on = settings.get("enforce_ergonomic_rotation", True)

    restricted_pairs = set()
    target_label = f"Rotation {rotation_idx}"

    for item in restrictions:
        if _normalize_rotation(item) in ("Both", target_label):
            restricted_pairs.add((item["worker"], item["station"]))

    active_cross_blocks = set(cross_rot_blocks or [])

    # Enforce active station locks only when the target station is an open base slot
    # and not already claimed by another present worker or blacklisted for that worker.
    lock_map = {}
    claimed_lock_stations = set()
    for item in locks:
        if _normalize_rotation(item) in ("Both", target_label):
            w_lk = item.get("worker")
            s_lk = item.get("station")
            if (
                w_lk in worker_set
                and w_lk not in lock_map
                and s_lk in base_slot_set
                and s_lk not in claimed_lock_stations
                and (w_lk, s_lk) not in restricted_pairs
            ):
                lock_map[w_lk] = s_lk
                claimed_lock_stations.add(s_lk)

    n_workers = len(worker_names)
    n_slots = len(slot_station_codes)
    if n_workers < n_slots:
        raise RuntimeError(
            f"Staffing bottleneck: {n_slots} station slots require coverage, "
            f"but only {n_workers} personnel are available."
        )

    cost = np.zeros((n_workers, n_slots))

    for i, w in enumerate(worker_names):
        person = crew_dict[w]
        is_lead = person.get("role") == "team_lead"
        skills = person.get("skills", {})

        prev_s = prev_assignments.get(w) if prev_assignments else None
        mirror_s = mirror_map.get(prev_s) if (mirror_map and prev_s) else None
        locked_station = lock_map.get(w)

        for j, s in enumerate(slot_station_codes):
            is_extra_slot = j >= num_base_slots

            if locked_station:
                if s == locked_station and not is_extra_slot:
                    cost[i, j] = LOCKED_IN_COST
                else:
                    cost[i, j] = INELIGIBLE_COST
                continue

            if is_lead and is_extra_slot:
                cost[i, j] = INELIGIBLE_COST
                continue

            if (w, s) in restricted_pairs or (w, s) in active_cross_blocks:
                cost[i, j] = INELIGIBLE_COST
                continue

            is_certified = skills.get(s, 0) >= 2
            if not is_certified:
                if is_lead and allow_uncertified_lead_emergency and not is_extra_slot:
                    c = UNCERTIFIED_LEAD_EMERGENCY_COST + np.random.uniform(0, noise)
                else:
                    cost[i, j] = INELIGIBLE_COST
                    continue
            else:
                prior_shifts = history_dict.get(w, {}).get(s, 0.0)
                c = prior_shifts + np.random.uniform(0, noise)
                if is_lead:
                    c += LEAD_LINE_COST

            if is_lead:
                if w in exempt_leads:
                    c += EXEMPT_LEAD_PENALTY
                if w in prev_leads:
                    c += LEAD_REPEAT_SHIFT_PENALTY

            if prev_s and s == prev_s:
                c += SAME_STATION_PENALTY
            elif mirror_s and s == mirror_s:
                c += MIRROR_STATION_PENALTY

            if ergonomics_on and prev_s in heavy_stations and s in heavy_stations:
                c += HEAVY_FATIGUE_PENALTY

            cost[i, j] = c

    w_idx, s_idx = linear_sum_assignment(cost)
    station_lists = {}
    forced_mirrors = []
    forced_same = []
    assigned_workers = set()

    for wi, si in zip(w_idx, s_idx):
        assigned_cost = cost[wi, si]
        w_name = worker_names[wi]
        s_code = slot_station_codes[si]

        if assigned_cost >= INELIGIBLE_COST:
            raise RuntimeError(
                f"Staffing bottleneck: Cannot staff '{s_code}'. Restrictions, locks, or absences "
                "leave zero eligible operators or Team Leads."
            )

        is_lead = crew_dict[w_name].get("role") == "team_lead"
        if w_name in lock_map and lock_map[w_name] == s_code:
            prev_s = prev_assignments.get(w_name) if prev_assignments else None
            mirror_s = mirror_map.get(prev_s) if (mirror_map and prev_s) else None
            if prev_s and s_code == prev_s:
                forced_same.append((w_name, s_code))
            elif mirror_s and s_code == mirror_s:
                forced_mirrors.append((w_name, s_code))
        else:
            effective_rot_cost = assigned_cost
            if is_lead:
                if effective_rot_cost >= UNCERTIFIED_LEAD_EMERGENCY_COST:
                    effective_rot_cost -= UNCERTIFIED_LEAD_EMERGENCY_COST
                else:
                    effective_rot_cost -= LEAD_LINE_COST
                if w_name in exempt_leads:
                    effective_rot_cost -= EXEMPT_LEAD_PENALTY
                if w_name in prev_leads:
                    effective_rot_cost -= LEAD_REPEAT_SHIFT_PENALTY

            if effective_rot_cost >= SAME_STATION_PENALTY:
                forced_same.append((w_name, s_code))
            elif effective_rot_cost >= MIRROR_STATION_PENALTY:
                forced_mirrors.append((w_name, s_code))

        station_lists.setdefault(s_code, []).append(w_name)
        assigned_workers.add(w_name)

    # Secondary Matching: Pair any remaining unrestricted operator(s) with Team Leads
    # assigned to cover bottlenecked base stations ("Operator/TeamLead").
    tl_stations = [
        s_code
        for s_code, workers in station_lists.items()
        if len(workers) == 1 and crew_dict.get(workers[0], {}).get("role") == "team_lead"
    ]
    remaining_ops = [
        w
        for w in worker_names
        if w not in assigned_workers and crew_dict.get(w, {}).get("role") == "operator"
    ]

    if tl_stations and remaining_ops:
        for idx_tl, tl_s in enumerate(list(tl_stations)):
            can_any_rem_stand = any(
                (op, tl_s) not in restricted_pairs
                and (op, tl_s) not in active_cross_blocks
                and lock_map.get(op) in (None, tl_s)
                for op in remaining_ops
            )
            if not can_any_rem_stand:
                swapped = False
                # Pass A: Swap a remaining operator onto another solo-operator station `other_s`
                # whose current operator can stand with the Team Lead at `tl_s`.
                for idx_op, rem_op in enumerate(list(remaining_ops)):
                    for other_s, workers in station_lists.items():
                        if len(workers) != 1:
                            continue
                        cur_op = workers[0]
                        if crew_dict.get(cur_op, {}).get("role") != "operator":
                            continue
                        if (
                            lock_map.get(cur_op) is not None
                            or (cur_op, tl_s) in restricted_pairs
                            or (cur_op, tl_s) in active_cross_blocks
                        ):
                            continue
                        if (
                            (rem_op, other_s) in restricted_pairs
                            or (rem_op, other_s) in active_cross_blocks
                            or lock_map.get(rem_op) not in (None, other_s)
                        ):
                            continue
                        if crew_dict[rem_op].get("skills", {}).get(other_s, 0) >= 2:
                            station_lists[other_s] = [rem_op]
                            remaining_ops[idx_op] = cur_op
                            swapped = True
                            break
                    if swapped:
                        break

                # Pass B: If `rem_op` is uncertified everywhere else (e.g., new trainee), swap the
                # Team Lead at `tl_s` with a certified operator at `other_s` who can cover `tl_s` solo.
                if not swapped:
                    tl_name = station_lists[tl_s][0]
                    if lock_map.get(tl_name) is None:
                        for other_s, workers in list(station_lists.items()):
                            if len(workers) != 1 or other_s == tl_s:
                                continue
                            cur_op = workers[0]
                            if crew_dict.get(cur_op, {}).get("role") != "operator":
                                continue
                            if (
                                lock_map.get(cur_op) is not None
                                or (cur_op, tl_s) in restricted_pairs
                                or (cur_op, tl_s) in active_cross_blocks
                                or crew_dict[cur_op].get("skills", {}).get(tl_s, 0) < 2
                            ):
                                continue
                            tl_ok = (
                                (tl_name, other_s) not in restricted_pairs
                                and (tl_name, other_s) not in active_cross_blocks
                                and (
                                    crew_dict[tl_name].get("skills", {}).get(other_s, 0) >= 2
                                    or allow_uncertified_lead_emergency
                                )
                            )
                            rem_ok = any(
                                (op, other_s) not in restricted_pairs
                                and (op, other_s) not in active_cross_blocks
                                and lock_map.get(op) in (None, other_s)
                                for op in remaining_ops
                            )
                            if tl_ok and rem_ok:
                                station_lists[tl_s] = [cur_op]
                                station_lists[other_s] = [tl_name]
                                tl_stations[idx_tl] = other_s
                                break

        sup_cost = np.zeros((len(remaining_ops), len(tl_stations)))
        for i, op in enumerate(remaining_ops):
            prev_s = prev_assignments.get(op) if prev_assignments else None
            mirror_s = mirror_map.get(prev_s) if (mirror_map and prev_s) else None
            locked_station = lock_map.get(op)

            for j, s in enumerate(tl_stations):
                if locked_station and locked_station != s:
                    sup_cost[i, j] = INELIGIBLE_COST
                    continue
                if (op, s) in restricted_pairs or (op, s) in active_cross_blocks:
                    sup_cost[i, j] = INELIGIBLE_COST
                    continue

                c = history_dict.get(op, {}).get(s, 0.0) + np.random.uniform(0, noise)
                if prev_s and s == prev_s:
                    c += SAME_STATION_PENALTY
                elif mirror_s and s == mirror_s:
                    c += MIRROR_STATION_PENALTY
                if ergonomics_on and prev_s in heavy_stations and s in heavy_stations:
                    c += HEAVY_FATIGUE_PENALTY
                sup_cost[i, j] = c

        op_idx, st_idx = linear_sum_assignment(sup_cost)
        for oi, si in zip(op_idx, st_idx):
            c_val = sup_cost[oi, si]
            if c_val >= INELIGIBLE_COST:
                continue
            op_name = remaining_ops[oi]
            s_code = tl_stations[si]
            tl_name = station_lists[s_code][0]
            station_lists[s_code] = [op_name, tl_name]

            if c_val >= SAME_STATION_PENALTY:
                forced_same.append((op_name, s_code))
            elif c_val >= MIRROR_STATION_PENALTY:
                forced_mirrors.append((op_name, s_code))

    assignment = {s_code: "/".join(workers) for s_code, workers in station_lists.items()}
    return assignment, forced_mirrors, forced_same


# ---------------------------------------------------------------------------
# DEFICIT, SURPLUS & TRAINING RESOLUTION SCHEDULER
# ---------------------------------------------------------------------------
def generate_schedule(absent_workers=None, max_retries=None):
    absent = absent_workers or []
    stations_cfg = load_stations()
    crew_list = load_crew()
    history = load_history()
    settings = load_settings()

    total_attempts = max_retries or settings.get("max_retries", 5)

    crew_dict = {get_full_name(p): p for p in crew_list}
    operators = [get_full_name(p) for p in crew_list if p.get("role") == "operator"]
    team_leads = [get_full_name(p) for p in crew_list if p.get("role") == "team_lead"]

    present_operators = [w for w in operators if w not in absent]
    available_leads = [w for w in team_leads if w not in absent]
    present_workers_set = set(present_operators) | set(available_leads)

    all_station_codes = get_all_station_codes(stations_cfg)
    high_priority_codes = get_high_priority_codes(stations_cfg)
    mirror_map = build_mirror_map(stations_cfg)

    raw_training_pairs = settings.get("training_pairs", [])
    valid_training = [
        tp for tp in raw_training_pairs
        if tp.get("trainee") not in absent
        and tp.get("trainer") not in absent
        and tp.get("trainee") != tp.get("trainer")
        and tp.get("station") in all_station_codes
    ]

    def get_training_info_for_rot(rot_idx):
        target = f"Rotation {rot_idx}"
        tp_rot = [
            tp for tp in valid_training
            if _normalize_rotation(tp) in ("Both", target)
        ]
        tp_stations = {tp["station"]: tp for tp in tp_rot}
        tp_workers = set()
        for tp in tp_rot:
            tp_workers.update([tp["trainee"], tp["trainer"]])

        tp_ops = sum(
            (crew_dict.get(tp["trainee"], {}).get("role") == "operator")
            + (crew_dict.get(tp["trainer"], {}).get("role") == "operator")
            for tp in tp_rot
        )
        return tp_rot, tp_stations, tp_workers, tp_ops

    _, tp_st1, tp_w1, tp_ops1 = get_training_info_for_rot(1)
    _, tp_st2, tp_w2, tp_ops2 = get_training_info_for_rot(2)

    total_positions = len(all_station_codes)
    demand_r1 = (total_positions - len(tp_st1)) + tp_ops1
    demand_r2 = (total_positions - len(tp_st2)) + tp_ops2
    effective_operator_demand = max(demand_r1, demand_r2)

    operator_deficit = max(0, effective_operator_demand - len(present_operators))
    training_station_codes = set(tp_st1.keys()) | set(tp_st2.keys())
    locked_station_codes = {
        lk.get("station")
        for lk in settings.get("station_locks", [])
        if lk.get("worker") in present_workers_set and lk.get("station") in all_station_codes
    }

    unlocked_low_stations = []
    locked_low_stations = []
    for st in stations_cfg:
        if str(st.get("priority", "")).strip().lower() == "low":
            for side_key in ("left", "right"):
                code = st.get(side_key)
                if code and code not in training_station_codes:
                    if code in locked_station_codes:
                        locked_low_stations.append(code)
                    else:
                        unlocked_low_stations.append(code)

    droppable_stations = unlocked_low_stations + locked_low_stations
    stations_to_drop_count = min(operator_deficit, len(droppable_stations))
    dropped_stations = droppable_stations[:stations_to_drop_count]
    active_stations = [s for s in all_station_codes if s not in dropped_stations]

    leads_needed = max(0, operator_deficit - stations_to_drop_count)
    available_floating_leads_r1 = [ld for ld in available_leads if ld not in tp_w1]
    available_floating_leads_r2 = [ld for ld in available_leads if ld not in tp_w2]

    min_available_leads = min(len(available_floating_leads_r1), len(available_floating_leads_r2))
    if leads_needed > min_available_leads:
        raise ValueError(
            f"Deficit of {operator_deficit} requires {leads_needed} Team Leads on the line, "
            f"but only {min_available_leads} unassigned leads are present."
        )

    display_name_map, name_collisions = build_display_name_map(crew_list)
    best_result = None
    min_penalty_score = float("inf")
    last_error = None

    open_stations_r1 = [s for s in active_stations if s not in tp_st1]
    open_ops_r1 = [w for w in present_operators if w not in tp_w1]
    surplus_r1 = max(0, len(open_ops_r1) - len(open_stations_r1))
    extra_high_r1 = [s for s in high_priority_codes if s in open_stations_r1][:surplus_r1]
    leads_needed_r1 = max(0, len(open_stations_r1) - len(open_ops_r1))

    open_stations_r2 = [s for s in active_stations if s not in tp_st2]
    open_ops_r2 = [w for w in present_operators if w not in tp_w2]
    surplus_r2 = max(0, len(open_ops_r2) - len(open_stations_r2))
    extra_high_r2 = [s for s in high_priority_codes if s in open_stations_r2][:surplus_r2]
    leads_needed_r2 = max(0, len(open_stations_r2) - len(open_ops_r2))

    # Build active lock maps per rotation so single-rotation pins & training pairs
    # block that worker from repeating the same station in the opposite rotation.
    def _get_active_locks_for_rot(rot_idx, open_base_stations, tp_workers):
        target_label = f"Rotation {rot_idx}"
        base_set = set(open_base_stations)
        restr_set = {
            (item.get("worker"), item.get("station"))
            for item in settings.get("station_restrictions", [])
            if _normalize_rotation(item) in ("Both", target_label)
        }
        l_map = {}
        claimed = set()
        for item in settings.get("station_locks", []):
            if _normalize_rotation(item) in ("Both", target_label):
                w_lk = item.get("worker")
                s_lk = item.get("station")
                if (
                    w_lk in present_workers_set
                    and w_lk not in tp_workers
                    and w_lk not in l_map
                    and s_lk in base_set
                    and s_lk not in claimed
                    and (w_lk, s_lk) not in restr_set
                ):
                    l_map[w_lk] = s_lk
                    claimed.add(s_lk)
        return l_map

    active_locks_r1 = _get_active_locks_for_rot(1, open_stations_r1, tp_w1)
    active_locks_r2 = _get_active_locks_for_rot(2, open_stations_r2, tp_w2)

    # Pre-Rotation-1 awareness of Rotation 2 pins and Rotation 2 training pairs
    r2_precommitted_map = {}
    r1_cross_blocks = set()
    r2_precommitted_leads = []

    for s_code, tp in tp_st2.items():
        if s_code in active_stations:
            for w_tp in (tp["trainee"], tp["trainer"]):
                if crew_dict.get(w_tp, {}).get("role") == "team_lead":
                    r2_precommitted_leads.append(w_tp)
                if _normalize_rotation(tp) == "Rotation 2" and active_locks_r1.get(w_tp) != s_code:
                    r2_precommitted_map[w_tp] = s_code
                    r1_cross_blocks.add((w_tp, s_code))

    for w_lk, s_lk in active_locks_r2.items():
        if crew_dict.get(w_lk, {}).get("role") == "team_lead":
            r2_precommitted_leads.append(w_lk)
        if active_locks_r1.get(w_lk) != s_lk and tp_st1.get(s_lk, {}).get("trainee") != w_lk and tp_st1.get(s_lk, {}).get("trainer") != w_lk:
            r2_precommitted_map[w_lk] = s_lk
            r1_cross_blocks.add((w_lk, s_lk))

    def _count_assigned_leads(assignment_dict):
        return sum(
            1
            for val in assignment_dict.values()
            for w in parse_station_workers(val)
            if crew_dict.get(w, {}).get("role") == "team_lead"
        )

    def _extract_tl_support(open_assignment_dict):
        supported = []
        for s_code, val in open_assignment_dict.items():
            workers = parse_station_workers(val)
            if len(workers) == 2:
                ops = [w for w in workers if crew_dict.get(w, {}).get("role") == "operator"]
                tls = [w for w in workers if crew_dict.get(w, {}).get("role") == "team_lead"]
                if len(ops) == 1 and len(tls) == 1:
                    supported.append((s_code, ops[0], tls[0]))
        return supported

    def solve_with_surplus_fallback(
        open_ops,
        floating_leads,
        rot_leads_needed,
        base_stations,
        extra_high,
        rot_idx,
        prev_map=None,
        prev_leads=None,
        cross_blocks=None,
    ):
        """Staff with certified operators first; fall back to Team Lead station support on bottlenecks."""
        target_rot = f"Rotation {rot_idx}"
        locked_leads = [
            ld
            for ld in floating_leads
            if any(
                lk.get("worker") == ld
                and lk.get("station") in base_stations
                and _normalize_rotation(lk) in ("Both", target_rot)
                for lk in settings.get("station_locks", [])
            )
        ]
        base_leads = floating_leads if rot_leads_needed > 0 else locked_leads
        allowed_base_leads = max(rot_leads_needed, len(locked_leads))
        base_pool = open_ops + base_leads

        # Stage 1: Operators + only the leads strictly needed for numerical headcount deficit
        for k in range(len(extra_high), -1, -1):
            candidate_slots = base_stations + extra_high[:k]
            if len(base_pool) < len(candidate_slots):
                continue
            try:
                res = solve_rotation(
                    base_pool,
                    candidate_slots,
                    crew_dict,
                    history,
                    rotation_idx=rot_idx,
                    prev_assignments=prev_map,
                    mirror_map=mirror_map,
                    settings=settings,
                    prev_shift_leads=prev_leads,
                    num_base_slots=len(base_stations),
                    allow_uncertified_lead_emergency=False,
                    cross_rot_blocks=cross_blocks,
                )
                if _count_assigned_leads(res[0]) <= allowed_base_leads:
                    return res
            except RuntimeError:
                pass

        # Stage 2 (Certified TL Support), Stage 3 (Emergency Uncertified TL Support),
        # & Stage 4 (Last-resort relaxation of cross_blocks ONLY if no operator/TL can cover the line)
        full_pool = open_ops + floating_leads
        last_stage_err = None
        fallback_configs = [(False, cross_blocks), (True, cross_blocks)]
        if cross_blocks:
            fallback_configs.append((True, None))

        for emergency_flag, active_blocks in fallback_configs:
            try:
                base_res = solve_rotation(
                    full_pool,
                    base_stations,
                    crew_dict,
                    history,
                    rotation_idx=rot_idx,
                    prev_assignments=prev_map,
                    mirror_map=mirror_map,
                    settings=settings,
                    prev_shift_leads=prev_leads,
                    num_base_slots=len(base_stations),
                    allow_uncertified_lead_emergency=emergency_flag,
                    cross_rot_blocks=active_blocks,
                )
            except RuntimeError as err:
                last_stage_err = err
                continue

            min_tls = _count_assigned_leads(base_res[0])
            for k in range(len(extra_high), 0, -1):
                candidate_slots = base_stations + extra_high[:k]
                if len(full_pool) < len(candidate_slots):
                    continue
                try:
                    res = solve_rotation(
                        full_pool,
                        candidate_slots,
                        crew_dict,
                        history,
                        rotation_idx=rot_idx,
                        prev_assignments=prev_map,
                        mirror_map=mirror_map,
                        settings=settings,
                        prev_shift_leads=prev_leads,
                        num_base_slots=len(base_stations),
                        allow_uncertified_lead_emergency=emergency_flag,
                        cross_rot_blocks=active_blocks,
                    )
                    if _count_assigned_leads(res[0]) <= min_tls:
                        return res
                except RuntimeError:
                    pass
            return base_res

        if last_stage_err is not None:
            raise last_stage_err
        raise RuntimeError("Staffing bottleneck: Unable to staff all active stations.")

    for attempt in range(1, total_attempts + 1):
        try:
            rot1_open, r1_mirrors, r1_same = solve_with_surplus_fallback(
                open_ops_r1,
                available_floating_leads_r1,
                leads_needed_r1,
                open_stations_r1,
                extra_high_r1,
                rot_idx=1,
                prev_map=r2_precommitted_map,
                prev_leads=r2_precommitted_leads,
                cross_blocks=r1_cross_blocks,
            )

            rot1 = dict(rot1_open)
            for s_code, tp in tp_st1.items():
                if s_code in active_stations:
                    rot1[s_code] = f"{tp['trainee']}/{tp['trainer']}"

            rot1_assigned = {w for val in rot1.values() for w in parse_station_workers(val)}
            rot1_leads = [w for w in rot1_assigned if crew_dict.get(w, {}).get("role") == "team_lead"]
            floating_leads_rot1 = [ld for ld in available_floating_leads_r1 if ld not in rot1_leads]
            unassigned_ops_rot1 = [w for w in present_operators if w not in rot1_assigned]

            # Record ALL Rotation 1 assignments (including training pairs, doubled surplus, and TL-supported stations)
            w_to_rot1 = {}
            for s, val in rot1.items():
                for worker in parse_station_workers(val):
                    w_to_rot1[worker] = s

            # Prevent workers who were pinned or paired in Rotation 1 from being assigned
            # to that same station in Rotation 2 (unless explicitly locked/paired in Rotation 2 as well).
            r2_cross_blocks = set()
            for s_code, tp in tp_st1.items():
                if s_code in active_stations and _normalize_rotation(tp) == "Rotation 1":
                    for w_tp in (tp["trainee"], tp["trainer"]):
                        if active_locks_r2.get(w_tp) != s_code:
                            r2_cross_blocks.add((w_tp, s_code))

            for w_lk, s_lk in active_locks_r1.items():
                if active_locks_r2.get(w_lk) != s_lk:
                    r2_cross_blocks.add((w_lk, s_lk))

            rot2_open, r2_mirrors, r2_same = solve_with_surplus_fallback(
                open_ops_r2,
                available_floating_leads_r2,
                leads_needed_r2,
                open_stations_r2,
                extra_high_r2,
                rot_idx=2,
                prev_map=w_to_rot1,
                prev_leads=rot1_leads,
                cross_blocks=r2_cross_blocks,
            )

            rot2 = dict(rot2_open)
            for s_code, tp in tp_st2.items():
                if s_code in active_stations:
                    rot2[s_code] = f"{tp['trainee']}/{tp['trainer']}"

            # Reconcile forced same-station & mirror-station lists across the final Rot 1 & Rot 2 boards
            forced_same = list(dict.fromkeys(r1_same + r2_same))
            forced_mirrors = list(dict.fromkeys(r1_mirrors + r2_mirrors))

            for s_code, tp in tp_st2.items():
                if s_code in active_stations and _normalize_rotation(tp) == "Rotation 2":
                    for w_tp in (tp["trainee"], tp["trainer"]):
                        prev_s = w_to_rot1.get(w_tp)
                        if prev_s == s_code and (w_tp, s_code) not in forced_same:
                            forced_same.append((w_tp, s_code))
                        elif prev_s and mirror_map.get(prev_s) == s_code and (w_tp, s_code) not in forced_mirrors:
                            forced_mirrors.append((w_tp, s_code))

            rot2_assigned = {w for val in rot2.values() for w in parse_station_workers(val)}
            rot2_leads = [w for w in rot2_assigned if crew_dict.get(w, {}).get("role") == "team_lead"]
            floating_leads_rot2 = [ld for ld in available_floating_leads_r2 if ld not in rot2_leads]
            unassigned_ops_rot2 = [w for w in present_operators if w not in rot2_assigned]

            surplus_stations_r1 = [
                s
                for s, val in rot1_open.items()
                if len(parse_station_workers(val)) == 2
                and all(crew_dict.get(w, {}).get("role") == "operator" for w in parse_station_workers(val))
            ]
            surplus_stations_r2 = [
                s
                for s, val in rot2_open.items()
                if len(parse_station_workers(val)) == 2
                and all(crew_dict.get(w, {}).get("role") == "operator" for w in parse_station_workers(val))
            ]
            tl_support_r1 = _extract_tl_support(rot1_open)
            tl_support_r2 = _extract_tl_support(rot2_open)

            penalty_score = (len(forced_same) * 100) + (len(forced_mirrors) * 10)

            candidate = {
                "rot1": rot1,
                "rot2": rot2,
                "rot1_leads": rot1_leads,
                "rot2_leads": rot2_leads,
                "floating_leads_rot1": floating_leads_rot1,
                "floating_leads_rot2": floating_leads_rot2,
                "unassigned_ops_rot1": unassigned_ops_rot1,
                "unassigned_ops_rot2": unassigned_ops_rot2,
                "surplus_stations_r1": surplus_stations_r1,
                "surplus_stations_r2": surplus_stations_r2,
                "tl_support_r1": tl_support_r1,
                "tl_support_r2": tl_support_r2,
                "forced_mirrors": forced_mirrors,
                "forced_same": forced_same,
                "active_stations": active_stations,
                "dropped_stations": dropped_stations,
                "stations_cfg": stations_cfg,
                "crew_dict": crew_dict,
                "display_name_map": display_name_map,
                "name_collisions": name_collisions,
                "absent_workers": absent,
                "attempts": attempt,
                "max_retries": total_attempts,
                "timestamp": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            }

            if penalty_score < min_penalty_score:
                min_penalty_score = penalty_score
                best_result = candidate

            if penalty_score == 0:
                return candidate
        except RuntimeError as err:
            last_error = err

    if best_result is not None:
        return best_result
    if last_error is not None:
        raise last_error
    raise RuntimeError("Unable to generate a valid schedule with current constraints.")


def commit_shift_history(rot1, rot2):
    """Record shift exposure (0.5 credits per rotation) for assigned crew members."""
    history = load_history()
    for rot in (rot1, rot2):
        for s, w in rot.items():
            for person in parse_station_workers(w):
                history.setdefault(person, {}).setdefault(s, 0.0)
                history[person][s] += 0.5
    save_history(history)


# ---------------------------------------------------------------------------
# EXCEL GENERATOR
# ---------------------------------------------------------------------------
def render_excel_schedule(
    rot1=None,
    rot2=None,
    floating_leads_rot1=None,
    floating_leads_rot2=None,
    stations_cfg=None,
    display_name_map=None,
    crew_dict=None,
    absent_workers=None,
    unassigned_ops_rot1=None,
    unassigned_ops_rot2=None,
    template_path=None,
    **kwargs,
):
    """Render shift assignment board into an Excel workbook."""
    schedule_ts = ""
    if isinstance(rot1, dict) and "rot1" in rot1:
        res = rot1
        schedule_ts = res.get("timestamp", "")
        rot1 = res.get("rot1", {})
        rot2 = res.get("rot2", {})
        floating_leads_rot1 = res.get("floating_leads_rot1", [])
        floating_leads_rot2 = res.get("floating_leads_rot2", [])
        unassigned_ops_rot1 = res.get("unassigned_ops_rot1")
        unassigned_ops_rot2 = res.get("unassigned_ops_rot2")
        stations_cfg = res.get("stations_cfg", [])
        display_name_map = res.get("display_name_map", {})
        crew_dict = crew_dict or res.get("crew_dict")
        if absent_workers is None:
            absent_workers = res.get("absent_workers")

    try:
        sheet_title = datetime.datetime.strptime(schedule_ts[:10], "%Y-%m-%d").strftime("%m-%d-%y")
    except ValueError:
        sheet_title = datetime.date.today().strftime("%m-%d-%y")

    settings = load_settings()
    export_mode = settings.get("excel_export_mode", "auto")
    target_file = template_path or find_template_file()

    if crew_dict is None:
        crew_list = load_crew()
        crew_dict = {get_full_name(p): p for p in crew_list}

    training_stations_r1 = {
        tp["station"]
        for tp in settings.get("training_pairs", [])
        if _normalize_rotation(tp) in ("Both", "Rotation 1")
    }
    training_stations_r2 = {
        tp["station"]
        for tp in settings.get("training_pairs", [])
        if _normalize_rotation(tp) in ("Both", "Rotation 2")
    }

    r1_assigned = {w for val in rot1.values() for w in parse_station_workers(val)}
    r2_assigned = {w for val in rot2.values() for w in parse_station_workers(val)}

    if absent_workers is None:
        present_set = (
            r1_assigned
            | r2_assigned
            | set(floating_leads_rot1 or [])
            | set(floating_leads_rot2 or [])
            | set(unassigned_ops_rot1 or [])
            | set(unassigned_ops_rot2 or [])
        )
        absent_workers = [w for w in crew_dict.keys() if w and w not in present_set]

    absent_set = set(absent_workers)
    if unassigned_ops_rot1 is None:
        unassigned_ops_rot1 = [
            w for w, p in crew_dict.items()
            if p.get("role") == "operator" and w not in r1_assigned and w not in absent_set
        ]
    if unassigned_ops_rot2 is None:
        unassigned_ops_rot2 = [
            w for w, p in crew_dict.items()
            if p.get("role") == "operator" and w not in r2_assigned and w not in absent_set
        ]

    wb = None
    if export_mode != "clean" and target_file and os.path.exists(target_file):
        try:
            wb = openpyxl.load_workbook(target_file)
        except Exception:
            wb = None

    if wb is None:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = sheet_title
    else:
        target_ws = None
        for keyword in ["schedule", "template", "copy", "sheet"]:
            for s in wb.sheetnames:
                if keyword in s.lower():
                    target_ws = wb[s]
                    break
            if target_ws:
                break

        ws = target_ws or wb.active
        ws.title = sheet_title
        for sheet_name in list(wb.sheetnames):
            if sheet_name != ws.title:
                try:
                    wb.remove(wb[sheet_name])
                except Exception:
                    pass

    col_widths = {1: 45, 2: 33, 3: 45, 4: 10, 5: 45, 6: 33, 7: 45}
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    merged_coords = [r.coord for r in ws.merged_cells.ranges]
    if "A1:C1" not in merged_coords:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=3)
    if "E1:G1" not in merged_coords:
        ws.merge_cells(start_row=1, start_column=5, end_row=1, end_column=7)

    ws.row_dimensions[1].height = 54
    ws.cell(1, 1).value = "1st Rotation"
    ws.cell(1, 1).font = FONT_MAIN_HEADER
    ws.cell(1, 1).alignment = ALIGN_CENTER
    for col in range(1, 4):
        ws.cell(1, col).fill = FILL_MAIN_HEADER
        ws.cell(1, col).border = BORDER_THIN

    ws.cell(1, 4).value = ""
    ws.cell(1, 4).fill = FILL_DIVIDER
    ws.cell(1, 4).border = None

    ws.cell(1, 5).value = "2nd Rotation"
    ws.cell(1, 5).font = FONT_MAIN_HEADER
    ws.cell(1, 5).alignment = ALIGN_CENTER
    for col in range(5, 8):
        ws.cell(1, col).fill = FILL_MAIN_HEADER
        ws.cell(1, col).border = BORDER_THIN

    ws.row_dimensions[2].height = 36
    for c_idx in (1, 5):
        safe_write_cell(ws, 2, c_idx, "Left", font=FONT_SUBHEADER, fill=FILL_SUBHEADER)
    for c_idx in (2, 6):
        safe_write_cell(ws, 2, c_idx, "Station", font=FONT_SUBHEADER, fill=FILL_SUBHEADER)
    for c_idx in (3, 7):
        safe_write_cell(ws, 2, c_idx, "Right", font=FONT_SUBHEADER, fill=FILL_SUBHEADER)
    safe_write_cell(ws, 2, 4, "", border=None, fill=FILL_DIVIDER)

    def write_person_box(target_ws, r, c_idx, worker, is_training_pair=False):
        if not worker:
            safe_write_cell(target_ws, r, c_idx, "—", font=FONT_MUTED, border=BORDER_THIN, fill=FILL_MUTED)
            return

        if "/" in worker:
            p1, p2 = worker.split("/", 1)
            d1 = display_name_map.get(p1, p1.split()[0])
            d2 = display_name_map.get(p2, p2.split()[0])
            disp_name = f"{d1}/{d2}"
            has_lead = (
                crew_dict.get(p1, {}).get("role") == "team_lead"
                or crew_dict.get(p2, {}).get("role") == "team_lead"
            )
            if has_lead:
                font_use, border_use, fill_use = Font(name="Arial", size=22, bold=True, color=LEAD_TEXT), BORDER_LEAD, FILL_LEAD
            elif is_training_pair:
                font_use, border_use, fill_use = FONT_TRAINING, BORDER_TRAINING, FILL_TRAINING
            else:
                font_use, border_use, fill_use = FONT_SURPLUS, BORDER_SURPLUS, FILL_SURPLUS

            safe_write_cell(target_ws, r, c_idx, disp_name, font=font_use, border=border_use, fill=fill_use)
            return

        disp_name = display_name_map.get(worker, worker.split()[0])
        is_lead = crew_dict.get(worker, {}).get("role") == "team_lead"
        safe_write_cell(
            target_ws,
            r,
            c_idx,
            disp_name,
            font=FONT_LEAD if is_lead else FONT_OPERATOR,
            border=BORDER_LEAD if is_lead else BORDER_THIN,
            fill=FILL_LEAD if is_lead else FILL_OPERATOR,
        )

    curr_row = 3
    for item in stations_cfg:
        row = int(item.get("row", curr_row))
        curr_row = max(curr_row, row + 1)

        left_code = item["left"]
        right_code = item.get("right")
        label = item["label"]

        ws.row_dimensions[row].height = 52
        safe_write_cell(ws, row, 2, label, font=FONT_STATION, fill=FILL_STATION)
        safe_write_cell(ws, row, 6, label, font=FONT_STATION, fill=FILL_STATION)
        safe_write_cell(ws, row, 4, "", border=None, fill=FILL_DIVIDER)

        is_single = not right_code
        w1_left = rot1.get(left_code, "")
        w1_right = w1_left if is_single else rot1.get(right_code, "")
        w2_left = rot2.get(left_code, "")
        w2_right = w2_left if is_single else rot2.get(right_code, "")

        write_person_box(ws, row, 1, w1_left, left_code in training_stations_r1)
        write_person_box(ws, row, 3, w1_right, (left_code if is_single else right_code) in training_stations_r1)
        write_person_box(ws, row, 5, w2_left, left_code in training_stations_r2)
        write_person_box(ws, row, 7, w2_right, (left_code if is_single else right_code) in training_stations_r2)

    floater_start = curr_row + 1
    for rng in list(ws.merged_cells.ranges):
        if rng.min_row >= floater_start or rng.max_row >= floater_start:
            try:
                ws.unmerge_cells(str(rng))
            except Exception:
                pass

    for r in range(floater_start, floater_start + 35):
        for c in range(1, 8):
            safe_clear_cell(ws, r, c)

    ws.row_dimensions[floater_start].height = 36
    for c in (1, 5):
        safe_write_cell(ws, floater_start, c, "Off-Line Support Leads", font=FONT_SECTION, border=None, fill=NO_FILL)
    for c in (2, 6):
        safe_write_cell(ws, floater_start, c, "Unassigned Staff", font=FONT_SECTION, border=None, fill=NO_FILL)
    for c in (3, 7):
        safe_write_cell(ws, floater_start, c, "Absences", font=FONT_SECTION, border=None, fill=NO_FILL)

    num_rows = max(
        len(floating_leads_rot1),
        len(floating_leads_rot2),
        len(unassigned_ops_rot1) if unassigned_ops_rot1 else 1,
        len(unassigned_ops_rot2) if unassigned_ops_rot2 else 1,
        len(absent_workers) if absent_workers else 1,
    )

    for idx in range(num_rows):
        r = floater_start + 1 + idx
        ws.row_dimensions[r].height = 46

        if idx < len(floating_leads_rot1):
            lead = floating_leads_rot1[idx]
            disp_lead = display_name_map.get(lead, lead.split()[0])
            safe_write_cell(ws, r, 1, f"⭐ {disp_lead}", font=FONT_LEAD, border=BORDER_LEAD, fill=FILL_LEAD)

        if idx < len(floating_leads_rot2):
            lead = floating_leads_rot2[idx]
            disp_lead = display_name_map.get(lead, lead.split()[0])
            safe_write_cell(ws, r, 5, f"⭐ {disp_lead}", font=FONT_LEAD, border=BORDER_LEAD, fill=FILL_LEAD)

        if unassigned_ops_rot1:
            if idx < len(unassigned_ops_rot1):
                disp_op1 = display_name_map.get(unassigned_ops_rot1[idx], unassigned_ops_rot1[idx].split()[0])
                safe_write_cell(ws, r, 2, disp_op1, font=FONT_OPERATOR, border=BORDER_THIN, fill=FILL_OPERATOR)
        elif idx == 0:
            safe_write_cell(ws, r, 2, "None", font=FONT_MUTED, border=BORDER_THIN, fill=FILL_MUTED)

        if unassigned_ops_rot2:
            if idx < len(unassigned_ops_rot2):
                disp_op2 = display_name_map.get(unassigned_ops_rot2[idx], unassigned_ops_rot2[idx].split()[0])
                safe_write_cell(ws, r, 6, disp_op2, font=FONT_OPERATOR, border=BORDER_THIN, fill=FILL_OPERATOR)
        elif idx == 0:
            safe_write_cell(ws, r, 6, "None", font=FONT_MUTED, border=BORDER_THIN, fill=FILL_MUTED)

        if absent_workers:
            if idx < len(absent_workers):
                disp_abs = display_name_map.get(absent_workers[idx], absent_workers[idx].split()[0])
                for col in (3, 7):
                    safe_write_cell(ws, r, col, disp_abs, font=FONT_ABSENT, border=BORDER_ABSENT, fill=FILL_ABSENT)
        elif idx == 0:
            for col in (3, 7):
                safe_write_cell(ws, r, col, "None", font=FONT_MUTED, border=BORDER_THIN, fill=FILL_MUTED)

    virtual_wb = io.BytesIO()
    wb.save(virtual_wb)
    virtual_wb.seek(0)
    return virtual_wb
