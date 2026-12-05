"""Unit tests for the Line Scheduling & Training Optimization Engine."""

import os
import sys
import openpyxl
import pytest

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))
import scheduler_engine as engine


@pytest.fixture
def isolated_env(tmp_path, monkeypatch):
    """Redirect storage paths to an isolated temporary directory for each test."""
    monkeypatch.setattr(engine, "DATA_DIR", str(tmp_path))
    monkeypatch.setattr(engine, "STATIONS_FILE", str(tmp_path / "stations.json"))
    monkeypatch.setattr(engine, "CREW_FILE", str(tmp_path / "crew.json"))
    monkeypatch.setattr(engine, "HISTORY_FILE", str(tmp_path / "history.json"))
    monkeypatch.setattr(engine, "SETTINGS_FILE", str(tmp_path / "settings.json"))
    monkeypatch.setattr(engine, "CURRENT_SCHEDULE_FILE", str(tmp_path / "current_schedule.json"))
    monkeypatch.setattr(engine, "SAVED_SCHEDULES_FILE", str(tmp_path / "saved_schedules.json"))
    engine.init_storage()
    return tmp_path


def test_team_leads_respect_training_matrix(isolated_env):
    """Ensure team leads filling in during deficits are only placed on certified stations."""
    engine.save_stations([
        {"label": "Station 1", "left": "ST1_L", "right": "ST1_R", "priority": "standard", "row": 3},
        {"label": "Station 2", "left": "ST2", "right": None, "priority": "standard", "row": 4},
        {"label": "Station 3", "left": "ST3", "right": None, "priority": "low", "row": 5},
    ])
    engine.save_crew([
        {"first_name": "Alice", "last_name": "Smith", "role": "operator", "skills": {"ST1_L": 2, "ST1_R": 2, "ST2": 2, "ST3": 2}},
        {"first_name": "Bob", "last_name": "Jones", "role": "operator", "skills": {"ST1_L": 2, "ST1_R": 2, "ST2": 2, "ST3": 2}},
        {"first_name": "Charlie", "last_name": "Brown", "role": "operator", "skills": {"ST1_L": 2, "ST1_R": 2, "ST3": 2}},
        {"first_name": "Lead", "last_name": "Alpha", "role": "team_lead", "skills": {"ST1_L": 3, "ST1_R": 3}},
        {"first_name": "Lead", "last_name": "Beta", "role": "team_lead", "skills": {"ST2": 3}},
    ])

    res = engine.generate_schedule(absent_workers=["Alice Smith", "Bob Jones"])
    assert res["rot1"]["ST2"] == "Lead Beta"
    assert res["rot2"]["ST2"] == "Lead Beta"


def test_high_priority_surplus_doubling_and_unassigned_staff(isolated_env):
    """Verify surplus manpower assigns up to 2 operators on high-priority stations and rotates them across lunch."""
    engine.save_stations([
        {"label": "Station 1", "left": "ST1", "right": None, "priority": "high", "row": 3},
        {"label": "Station 2", "left": "ST2", "right": None, "priority": "standard", "row": 4},
        {"label": "Station 3", "left": "ST3", "right": None, "priority": "low", "row": 5},
    ])
    engine.save_crew([
        {"first_name": "Alice", "last_name": "One", "role": "operator", "skills": {"ST1": 2, "ST2": 2, "ST3": 2}},
        {"first_name": "Bob", "last_name": "Two", "role": "operator", "skills": {"ST1": 2, "ST2": 2, "ST3": 2}},
        {"first_name": "Charlie", "last_name": "Three", "role": "operator", "skills": {"ST1": 2, "ST2": 2, "ST3": 2}},
        {"first_name": "Diana", "last_name": "Four", "role": "operator", "skills": {"ST1": 2, "ST2": 2, "ST3": 2}},
        {"first_name": "Evan", "last_name": "Five", "role": "operator", "skills": {"ST1": 2, "ST2": 2, "ST3": 2}},
        {"first_name": "Quincy", "last_name": "Lead", "role": "team_lead", "skills": {"ST1": 3, "ST2": 3, "ST3": 3}},
    ])

    res = engine.generate_schedule(absent_workers=[])
    r1_st1_workers = set(engine.parse_station_workers(res["rot1"]["ST1"]))
    r2_st1_workers = set(engine.parse_station_workers(res["rot2"]["ST1"]))

    assert len(r1_st1_workers) == 2
    assert len(r2_st1_workers) == 2
    assert r1_st1_workers.isdisjoint(r2_st1_workers)
    assert len(engine.parse_station_workers(res["rot1"]["ST2"])) == 1
    assert len(engine.parse_station_workers(res["rot1"]["ST3"])) == 1
    assert len(res["unassigned_ops_rot1"]) == 1
    assert len(res["unassigned_ops_rot2"]) == 1

    wb = openpyxl.load_workbook(engine.render_excel_schedule(res))
    ws = wb.active
    assert ws.cell(7, 1).value == "Off-Line Support Leads"
    assert ws.cell(7, 2).value == "Unassigned Staff"
    assert ws.cell(7, 3).value == "Absences"
    assert ws.cell(7, 5).value == "Off-Line Support Leads"
    assert ws.cell(7, 6).value == "Unassigned Staff"
    assert ws.cell(7, 7).value == "Absences"
    assert ws.cell(8, 2).value not in (None, "", "None")
    assert ws.cell(8, 3).value == "None"


def test_bottleneck_station_pairs_remaining_operator_with_team_lead(isolated_env):
    """When no certified operator can take a station, a certified TL supports the remaining operator in that station."""
    engine.save_stations([
        {"label": "110 L", "left": "110LR", "right": "110LF", "priority": "standard", "row": 3},
        {"label": "140", "left": "140LS", "right": None, "priority": "standard", "row": 4},
    ])
    engine.save_crew([
        {"first_name": "Alice", "last_name": "Smith", "role": "operator", "skills": {"110LR": 2, "110LF": 2}},
        {"first_name": "Bob", "last_name": "Johnson", "role": "operator", "skills": {"110LR": 2, "110LF": 2}},
        {"first_name": "Charlie", "last_name": "Williams", "role": "operator", "skills": {"110LR": 2, "110LF": 2}},
        {"first_name": "Quincy", "last_name": "Taylor", "role": "team_lead", "skills": {"110LR": 2, "110LF": 2, "140LS": 2}},
        {"first_name": "Rachel", "last_name": "Moore", "role": "team_lead", "skills": {"110LR": 2, "110LF": 2, "140LS": 2}},
    ])

    res = engine.generate_schedule(absent_workers=[])
    r1_140 = engine.parse_station_workers(res["rot1"]["140LS"])
    r2_140 = engine.parse_station_workers(res["rot2"]["140LS"])

    assert len(r1_140) == 2
    assert len(r2_140) == 2
    assert res["crew_dict"][r1_140[0]]["role"] == "operator"
    assert res["crew_dict"][r1_140[1]]["role"] == "team_lead"
    assert res["crew_dict"][r2_140[0]]["role"] == "operator"
    assert res["crew_dict"][r2_140[1]]["role"] == "team_lead"
    assert r1_140[0] != r2_140[0]
    assert r1_140[1] != r2_140[1]
    assert res["unassigned_ops_rot1"] == []
    assert res["unassigned_ops_rot2"] == []


def test_lock_on_dropped_or_training_station_does_not_brick_solver(isolated_env):
    """Ensure a lock pointing to a training-pair station releases cleanly without blocking schedule generation."""
    engine.save_stations([
        {"label": "110 L", "left": "110LR", "right": "110LF", "priority": "standard", "row": 3},
        {"label": "150", "left": "150", "right": None, "priority": "low", "row": 4},
    ])
    engine.save_crew([
        {"first_name": "Alice", "last_name": "Smith", "role": "operator", "skills": {"110LR": 2, "110LF": 2, "150": 2}},
        {"first_name": "Bob", "last_name": "Johnson", "role": "operator", "skills": {"110LR": 2, "110LF": 2, "150": 2}},
        {"first_name": "Charlie", "last_name": "Williams", "role": "operator", "skills": {"110LR": 2, "110LF": 2, "150": 2}},
        {"first_name": "Quincy", "last_name": "Taylor", "role": "team_lead", "skills": {"110LR": 2, "110LF": 2, "150": 2}},
    ])
    engine.save_settings({
        "station_locks": [{"worker": "Charlie Williams", "station": "110LR", "rotation": "Both"}],
        "station_restrictions": [],
        "training_pairs": [{"station": "110LR", "trainee": "Alice Smith", "trainer": "Quincy Taylor", "rotation": "Both"}],
        "exempt_leads": [],
        "heavy_stations": [],
        "enforce_ergonomic_rotation": True,
        "max_retries": 3,
    })

    res = engine.generate_schedule(absent_workers=[])
    assert res["rot1"]["110LR"] == "Alice Smith/Quincy Taylor"
    assert res["rot1"]["110LF"] in ("Bob Johnson", "Charlie Williams")
    assert res["rot1"]["150"] in ("Bob Johnson", "Charlie Williams")


def test_excel_zero_absences_does_not_mark_unassigned_operator_absent(isolated_env):
    """Ensure operators unassigned in both rotations are not misclassified as absent when absent_workers is empty."""
    stations_cfg = [
        {"label": "Station 1", "left": "ST1", "right": None, "priority": "standard", "row": 3},
    ]
    crew_list = [
        {"first_name": "Alice", "last_name": "One", "role": "operator", "skills": {"ST1": 2}},
        {"first_name": "Charlie", "last_name": "Three", "role": "operator", "skills": {"ST1": 2}},
    ]
    crew_dict = {engine.get_full_name(p): p for p in crew_list}
    disp_map, _ = engine.build_display_name_map(crew_list)

    sched = {
        "rot1": {"ST1": "Alice One"},
        "rot2": {"ST1": "Alice One"},
        "floating_leads_rot1": [],
        "floating_leads_rot2": [],
        "unassigned_ops_rot1": ["Charlie Three"],
        "unassigned_ops_rot2": ["Charlie Three"],
        "stations_cfg": stations_cfg,
        "display_name_map": disp_map,
        "crew_dict": crew_dict,
        "absent_workers": [],
        "timestamp": "2026-12-05 08:00:00",
    }

    wb = openpyxl.load_workbook(engine.render_excel_schedule(sched))
    ws = wb.active
    assert ws.cell(6, 2).value == "Charlie"
    assert ws.cell(6, 6).value == "Charlie"
    assert ws.cell(6, 3).value == "None"
    assert ws.cell(6, 7).value == "None"
