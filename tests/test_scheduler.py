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

    # 2 operators absent -> ST3 (low) dropped, 1 lead needed on ST2 -> must choose Lead Beta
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

    # Verify Excel export renders Off-Line Support Leads, Unassigned Staff, and Absences columns
    wb = openpyxl.load_workbook(engine.render_excel_schedule(res))
    ws = wb["Schedule"]
    assert ws.cell(7, 1).value == "Off-Line Support Leads"
    assert ws.cell(7, 2).value == "Unassigned Staff"
    assert ws.cell(7, 3).value == "Absences"
    assert ws.cell(7, 5).value == "Off-Line Support Leads"
    assert ws.cell(7, 6).value == "Unassigned Staff"
    assert ws.cell(7, 7).value == "Absences"
    assert ws.cell(8, 2).value not in (None, "", "None")
    assert ws.cell(8, 3).value == "None"