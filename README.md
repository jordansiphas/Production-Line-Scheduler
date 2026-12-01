# Production Line Scheduling & Training Matrix Optimizer

A constraint-based shift scheduling and training matrix web application built with **Python**, **SciPy**, **Pandas**, **Streamlit**, and **OpenPyXL**. It automates two-rotation operator assignments across multi-station production lines while enforcing skill certifications, ergonomic rotation rules, call-off deficits, manpower surpluses, and paired training.

<!-- Optional: Add screenshots once captured
![Shift Rotation Board](assets/schedule_board.png)
-->

## Key Features

* **Mathematical Assignment Optimization:** Uses the Hungarian algorithm (`scipy.optimize.linear_sum_assignment`) with a tiered cost matrix to minimize cumulative station exposure while applying weighted penalties against repeat stations, mirror stations, and back-to-back heavy-load assignments.
* **Three-Tier Station Priority (`high`, `standard`, `low`):**
  * **`high`:** Assigned up to 2 qualified operators during a manpower surplus, rotating both operators to fresh stations across lunch.
  * **`standard`:** Core single-operator line positions.
  * **`low`:** Dropped first during call-off deficits before pulling Team Leads onto the line.
* **Certified Team Lead Fill-In:** Team Leads remain floating by default and are strictly filtered by their training matrix certifications (`>= 2`) whenever staffing deficits require them to cover a station.
* **Paired Training & Surplus Tracking:** Supports `Trainee/Trainer` pairings with automatic staffing demand adjustments, splits exposure credit (`0.5` per rotation), and tracks unassigned surplus staff per rotation.
* **Interactive Management & Excel Export:** Includes live editors for crew skills, station layout, quick worker swaps, position overrides, versioned schedule archiving, and formatted `.xlsx` floor-board exports labeled by date (`mm-dd-yy`) with Off-Line Support Leads, Unassigned Staff, and Absences columns.

## Project Structure

```text
scheduler/
├── app.py                     # Streamlit UI and interactive editors
├── scheduler_engine.py        # Optimization solver, persistence, and Excel renderer
├── scheduler_launcher.bat     # Windows launcher with fallback dependency install
├── requirements.txt           # Python dependencies
├── data/
│   ├── crew.json              # Anonymized crew roster & skill matrix
│   ├── history.json           # Cumulative shift exposure counters
│   ├── settings.json          # Locks, restrictions, training pairs & ergonomics
│   └── stations.json          # Line layout, mirror pairs & station priorities
└── tests/
    └── test_scheduler.py      # Pytest unit test suite
```

## Quick Start

### Windows (One-Click)
Double-click `scheduler_launcher.bat`. It launches the app using your active Python environment and installs packages from `requirements.txt` only if the initial launch fails.

### Manual / Cross-Platform
```bash
pip install -r requirements.txt
streamlit run app.py
```

### Run Unit Tests
```bash
pytest
```

## Tech Stack

* **Optimization:** SciPy (`linear_sum_assignment`), NumPy
* **Data & UI:** Pandas, Streamlit
* **Reporting:** OpenPyXL
* **Testing:** Pytest