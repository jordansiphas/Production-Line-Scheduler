"""Line Crew Dispatch & Training Matrix Application."""

import datetime
import importlib
import pandas as pd
import scheduler_engine as engine
import streamlit as st

# Reload engine module on rerun so updates to scheduler_engine.py take effect immediately
importlib.reload(engine)

st.set_page_config(
    page_title="Line Crew Dispatch & Training Planner", layout="wide"
)

engine.init_storage()

st.title("🏭 Production Line Scheduling & Training Matrix")

tab_schedule, tab_skills, tab_stations, tab_history, tab_settings = st.tabs([
    "📅 Daily Schedule Generator",
    "🎓 Training Matrix & Skills Editor",
    "🏭 Station & Line Layout Editor",
    "📊 Exposure History & Analytics",
    "⚙️ Advanced Settings",
])


def _extract_manual_tl_support(rot_dict, training_stations, leads_set, ops_set):
    supported = []
    for s_code, val in rot_dict.items():
        if s_code in training_stations:
            continue
        workers = engine.parse_station_workers(val)
        if len(workers) == 2:
            ops = [w for w in workers if w in ops_set]
            tls = [w for w in workers if w in leads_set]
            if len(ops) == 1 and len(tls) == 1:
                supported.append((s_code, ops[0], tls[0]))
    return supported


def _sync_schedule_state(schedule_obj, r1, r2, leads, operators):
    """Synchronize manual rotation changes across in-memory state and Excel preview."""
    schedule_obj["rot1"] = r1
    schedule_obj["rot2"] = r2
    absent_set = set(schedule_obj.get("absent_workers", []))
    r1_assigned = {p for val in r1.values() for p in engine.parse_station_workers(val)}
    r2_assigned = {p for val in r2.values() for p in engine.parse_station_workers(val)}

    leads_set = set(leads)
    ops_set = set(operators)
    settings_cur = engine.load_settings()
    tp_r1 = {
        tp["station"]
        for tp in settings_cur.get("training_pairs", [])
        if tp.get("rotation", "Both") in ("Both", "Rotation 1")
    }
    tp_r2 = {
        tp["station"]
        for tp in settings_cur.get("training_pairs", [])
        if tp.get("rotation", "Both") in ("Both", "Rotation 2")
    }

    schedule_obj["rot1_leads"] = [w for w in r1_assigned if w in leads_set]
    schedule_obj["rot2_leads"] = [w for w in r2_assigned if w in leads_set]
    schedule_obj["floating_leads_rot1"] = [
        ld for ld in leads if ld not in r1_assigned and ld not in absent_set
    ]
    schedule_obj["floating_leads_rot2"] = [
        ld for ld in leads if ld not in r2_assigned and ld not in absent_set
    ]
    schedule_obj["unassigned_ops_rot1"] = [
        op for op in operators if op not in r1_assigned and op not in absent_set
    ]
    schedule_obj["unassigned_ops_rot2"] = [
        op for op in operators if op not in r2_assigned and op not in absent_set
    ]
    schedule_obj["tl_support_r1"] = _extract_manual_tl_support(r1, tp_r1, leads_set, ops_set)
    schedule_obj["tl_support_r2"] = _extract_manual_tl_support(r2, tp_r2, leads_set, ops_set)

    st.session_state["last_schedule"] = schedule_obj
    st.session_state["schedule_saved"] = False
    st.session_state["last_excel_bytes"] = engine.render_excel_schedule(schedule_obj)
    st.session_state["history_committed"] = False


# ---------------------------------------------------------------------------
# TAB 1: DAILY SCHEDULE GENERATOR
# ---------------------------------------------------------------------------
with tab_schedule:
    crew = engine.load_crew()
    stations_cfg = engine.load_stations()
    settings = engine.load_settings()

    crew_dict = {engine.get_full_name(p): p for p in crew}
    all_workers = list(crew_dict.keys())
    operators = [w for w, p in crew_dict.items() if p.get("role") == "operator"]
    team_leads = [w for w, p in crew_dict.items() if p.get("role") == "team_lead"]

    droppable_labels = [
        st_item["label"]
        for st_item in stations_cfg
        if str(st_item.get("priority", "")).strip().lower() == "low"
    ]
    high_priority_labels = [
        st_item["label"]
        for st_item in stations_cfg
        if str(st_item.get("priority", "")).strip().lower() == "high"
    ]

    # Startup: Load active saved schedule if available
    if "last_schedule" not in st.session_state:
        saved_sched = engine.load_current_schedule()
        if saved_sched:
            try:
                st.session_state["last_excel_bytes"] = engine.render_excel_schedule(saved_sched)
                st.session_state["last_schedule"] = saved_sched
                st.session_state["schedule_saved"] = True
                st.session_state["active_save_name"] = saved_sched.get("save_name", "Active Shift Schedule")
                st.session_state["history_committed"] = False
            except Exception:
                pass

    # -------------------------------------------------------------------------
    # SCHEDULE ARCHIVE & VERSION MANAGER
    # -------------------------------------------------------------------------
    with st.expander("📁 Saved Schedules & Version History", expanded=False):
        saved_archive = engine.load_saved_schedules()

        if saved_archive:
            st.markdown("##### 📂 Load or Manage Existing Schedules")
            sched_ids = sorted(saved_archive.keys(), reverse=True)

            selected_sched_id = st.selectbox(
                "Select a Saved Schedule:",
                options=sched_ids,
                format_func=lambda sid: f"{saved_archive[sid]['name']} — ({saved_archive[sid]['timestamp']})",
                key="saved_sched_dropdown",
            )

            selected_entry = saved_archive[selected_sched_id]
            st.caption(
                f"🕒 Saved: **{selected_entry['timestamp']}** | 📋 Coverage: **{selected_entry.get('summary', '')}**"
            )

            c_load, c_ren_txt, c_ren_btn, c_del = st.columns([1.5, 2.5, 1, 1.2])

            with c_load:
                if st.button("📥 Load Schedule", type="secondary"):
                    loaded_sched = selected_entry["data"]
                    st.session_state["last_schedule"] = loaded_sched
                    st.session_state["schedule_saved"] = True
                    st.session_state["active_save_name"] = selected_entry.get("name", selected_sched_id)
                    st.session_state["last_excel_bytes"] = engine.render_excel_schedule(loaded_sched)
                    st.session_state["history_committed"] = False
                    st.success(f"Loaded schedule '{selected_entry['name']}'!")
                    st.rerun()

            with c_ren_txt:
                new_name_val = st.text_input(
                    "New Label:",
                    value=selected_entry["name"],
                    key="rename_sched_input",
                    label_visibility="collapsed",
                )

            with c_ren_btn:
                if st.button("✏️ Rename"):
                    if new_name_val.strip():
                        engine.rename_saved_schedule(selected_sched_id, new_name_val)
                        if st.session_state.get("active_save_name") == selected_entry["name"]:
                            st.session_state["active_save_name"] = new_name_val.strip()
                        st.success("Renamed schedule!")
                        st.rerun()

            with c_del:
                if st.button("🗑️ Delete"):
                    engine.delete_saved_schedule(selected_sched_id)
                    st.success("Deleted schedule record.")
                    st.rerun()

            st.divider()

        if "last_schedule" in st.session_state:
            st.markdown("##### 💾 Save Active Schedule")
            c_sname, c_sbtn = st.columns([3, 1])
            with c_sname:
                default_save_name = f"Shift Schedule - {datetime.date.today().isoformat()}"
                save_name_input = st.text_input(
                    "Schedule Name / Shift Label:",
                    value=st.session_state.get("active_save_name") or default_save_name,
                    key="save_current_sched_name",
                )
            with c_sbtn:
                st.write("")
                st.write("")
                if st.button("💾 Save Schedule", type="primary", key="save_current_btn"):
                    curr = st.session_state["last_schedule"]
                    entry = engine.save_schedule(curr, save_name_input)
                    st.session_state["schedule_saved"] = True
                    st.session_state["active_save_name"] = entry["name"]
                    st.success(f"Saved schedule '{entry['name']}' to disk!")
                    st.rerun()

    # -------------------------------------------------------------------------
    # CALL-OFFS, SURPLUS & DEFICIT CONTROLS
    # -------------------------------------------------------------------------
    col_ctrl, col_info = st.columns([2, 1])

    with col_ctrl:
        absent = st.multiselect(
            "Select Call-Offs / Absences for Today:",
            options=all_workers,
            help="Select absent personnel. Coverage balances deficits, high-priority surplus doubling, and training pairs.",
        )

        total_stations = len(engine.get_all_station_codes(stations_cfg))
        training_pairs = settings.get("training_pairs", [])
        active_tp = [
            tp for tp in training_pairs
            if tp.get("trainee") not in absent
            and tp.get("trainer") not in absent
            and tp.get("trainee") != tp.get("trainer")
        ]

        def get_rot_demand(r_idx):
            target = f"Rotation {r_idx}"
            tp_r = [tp for tp in active_tp if tp.get("rotation", "Both") in ("Both", target)]
            tp_st = {tp["station"] for tp in tp_r}
            tp_ops = sum(
                (crew_dict.get(tp["trainee"], {}).get("role") == "operator")
                + (crew_dict.get(tp["trainer"], {}).get("role") == "operator")
                for tp in tp_r
            )
            return (total_stations - len(tp_st)) + tp_ops

        demand_r1 = get_rot_demand(1) if active_tp else total_stations
        demand_r2 = get_rot_demand(2) if active_tp else total_stations
        effective_operator_demand = max(demand_r1, demand_r2)

        present_ops_count = len([w for w in operators if w not in absent])
        operator_deficit = max(0, effective_operator_demand - present_ops_count)
        operator_surplus = max(0, present_ops_count - effective_operator_demand)
        call_offs = len([w for w in absent if w in operators])
        leads_present = len([w for w in team_leads if w not in absent])

        extra_training_ops = effective_operator_demand - total_stations
        training_caption = f" | Training Extra Demand: +{extra_training_ops}" if extra_training_ops > 0 else ""

        if operator_surplus > 0:
            st.caption(
                f"Operator Surplus: **+{operator_surplus}** (Present: {present_ops_count} | "
                f"Base Demand: {effective_operator_demand}{training_caption}) | "
                f"Leads Present: **{leads_present}**"
            )
        else:
            st.caption(
                f"Total Deficit: **{operator_deficit}** (Call-offs: {call_offs} | "
                f"Roster Vacancy: {max(0, total_stations - len(operators))}{training_caption}) | "
                f"Leads Present: **{leads_present}**"
            )

        gen_clicked = st.button("🚀 Generate Shift Schedule", type="primary")

    with col_info:
        num_droppable = len(droppable_labels)
        num_high = len(engine.get_high_priority_codes(stations_cfg))
        if operator_surplus > 0:
            doubled_preview = ", ".join(high_priority_labels[:operator_surplus])
            if num_high > 0:
                st.success(
                    f"Surplus of +{operator_surplus}: High-priority station(s) "
                    f"(**{doubled_preview}**) eligible for 2 operators. Remaining staff listed as unassigned."
                )
            else:
                st.info(
                    f"Surplus of +{operator_surplus}: No stations marked 'high' priority. "
                    "Extra operators will be listed as unassigned staff."
                )
        elif operator_deficit == 0:
            st.info("Full Staffing: All line stations active. Team Leads remain floating unless station support is needed.")
        elif operator_deficit <= num_droppable:
            dropped_preview = ", ".join(droppable_labels[:operator_deficit])
            st.warning(
                f"Deficit of {operator_deficit}: Low-priority station(s) (**{dropped_preview}**) "
                "left unstaffed. Team Leads remain floating unless station support is needed."
            )
        else:
            leads_needed_count = operator_deficit - num_droppable
            st.error(
                f"Deficit of {operator_deficit}: All low-priority stations dropped. "
                f"**{leads_needed_count}** Team Lead(s) assigned to line stations."
            )

    if gen_clicked:
        try:
            result = engine.generate_schedule(absent_workers=absent)
            st.session_state["last_schedule"] = result
            st.session_state["schedule_saved"] = False
            st.session_state["active_save_name"] = None
            st.session_state["history_committed"] = False
            st.session_state["last_excel_bytes"] = engine.render_excel_schedule(result)
        except Exception as e:
            # Render error inline so remaining tabs stay populated and interactive
            st.error(f"Scheduling Error: {e}")

    if "last_schedule" in st.session_state:
        res = st.session_state["last_schedule"]
        rot1, rot2 = res["rot1"], res["rot2"]
        active_stations_cfg = res["stations_cfg"]
        disp_map = res["display_name_map"]
        collisions = res.get("name_collisions", [])
        forced_mirrors = res.get("forced_mirrors", [])
        forced_same = res.get("forced_same", [])
        dropped_stations = res.get("dropped_stations", [])
        tl_sup_r1 = res.get("tl_support_r1", [])
        tl_sup_r2 = res.get("tl_support_r2", [])
        max_passes = res.get("max_retries", 5)

        def disp(full_name):
            if not full_name:
                return ""
            if "/" in full_name:
                p1, p2 = full_name.split("/", 1)
                return f"{disp_map.get(p1, p1.split()[0])}/{disp_map.get(p2, p2.split()[0])}"
            return disp_map.get(full_name, full_name.split()[0])

        if st.session_state.get("schedule_saved", False):
            sched_label = st.session_state.get("active_save_name", "Active Saved Schedule")
            st.success(f"🟢 **Schedule Saved:** `{sched_label}`")
        else:
            st.warning(
                "🟠 **Unsaved Draft:** Any manual adjustments or newly generated plans are in memory only. "
                "Open **Saved Schedules & Version History** above to save."
            )

        if collisions:
            st.warning(
                f"⚠️ **Name Collision Detected:** Crew members share first name(s): **{', '.join(collisions)}**. "
                "Displaying last names where applicable."
            )

        if dropped_stations:
            st.info(f"ℹ️ **Unstaffed Line Position(s):** {', '.join(dropped_stations)} dropped due to call-off priority.")

        if tl_sup_r1 or tl_sup_r2:
            sup_parts = []
            if tl_sup_r1:
                r1_items = ", ".join(f"{disp(op)}/{disp(tl)} ({s})" for s, op, tl in tl_sup_r1)
                sup_parts.append(f"**1st Rot:** {r1_items}")
            if tl_sup_r2:
                r2_items = ", ".join(f"{disp(op)}/{disp(tl)} ({s})" for s, op, tl in tl_sup_r2)
                sup_parts.append(f"**2nd Rot:** {r2_items}")
            st.info(
                "🛡️ **Team Lead Station Support Active:** Remaining operator(s) paired with a Team Lead "
                f"due to station skill or constraint bottleneck — {' | '.join(sup_parts)}"
            )

        if forced_mirrors:
            mirror_strs = [f"{disp(w)} ({s})" for w, s in forced_mirrors]
            st.warning(
                f"⚠️ **Mirror Station Required by Constraints:** {', '.join(mirror_strs)} "
                f"assigned post-lunch (unavoidable after {max_passes} full search passes)."
            )

        if forced_same:
            same_strs = [f"{disp(w)} ({s})" for w, s in forced_same]
            st.error(
                f"🚨 **Same Station Required by Constraints:** {', '.join(same_strs)} "
                f"could not be rotated to a fresh station even after {max_passes} passes."
            )

        # Shift Rotation Board Display
        board = []
        for item in active_stations_cfg:
            label = item["label"]
            left_st = item["left"]
            right_st = item.get("right")
            is_single = not right_st

            w1_l = rot1.get(left_st, "")
            w1_r = w1_l if is_single else rot1.get(right_st, "")
            w2_l = rot2.get(left_st, "")
            w2_r = w2_l if is_single else rot2.get(right_st, "")

            board.append({
                "1st Rot (Left)": disp(w1_l) or "—",
                "Station": label,
                "1st Rot (Right)": disp(w1_r) or "—",
                " | ": " | ",
                "2nd Rot (Left)": disp(w2_l) or "—",
                "Station ": label,
                "2nd Rot (Right)": disp(w2_r) or "—",
            })

        st.subheader("Shift Rotation Plan")
        st.dataframe(pd.DataFrame(board), use_container_width=True, hide_index=True)

        # ---------------------------------------------------------------------
        # MANUAL ADJUSTMENTS
        # ---------------------------------------------------------------------
        with st.expander("✏️ Manually Adjust Schedule Assignments & Swaps", expanded=False):
            st.markdown(
                "Modify any station assignment. Adjustments update the active draft "
                "and can be exported, committed to history, or saved."
            )

            col_swap, col_override = st.columns(2)

            with col_swap:
                st.markdown("##### 🔀 Quick Worker Swap")
                swap_rot = st.selectbox(
                    "Select Rotation to Swap In:",
                    ["Rotation 1", "Rotation 2", "Both Rotations"],
                    key="swap_rot_sel",
                )
                working_pool = sorted([w for w in all_workers if w not in res.get("absent_workers", absent)])
                if len(working_pool) >= 2:
                    swap_w1 = st.selectbox("Worker 1:", options=working_pool, key="sw_w1")
                    swap_w2 = st.selectbox(
                        "Worker 2:",
                        options=working_pool,
                        index=1,
                        key="sw_w2",
                    )

                    if st.button("🔀 Execute Swap", type="secondary"):
                        if swap_w1 != swap_w2:
                            target_rots = []
                            if swap_rot in ("Rotation 1", "Both Rotations"):
                                target_rots.append(rot1)
                            if swap_rot in ("Rotation 2", "Both Rotations"):
                                target_rots.append(rot2)

                            for target_dict in target_rots:
                                st1 = next(
                                    (s for s, val in target_dict.items() if swap_w1 in engine.parse_station_workers(val)),
                                    None,
                                )
                                st2 = next(
                                    (s for s, val in target_dict.items() if swap_w2 in engine.parse_station_workers(val)),
                                    None,
                                )
                                if st1 and st2 and st1 != st2:
                                    w_list1 = [
                                        swap_w2 if w == swap_w1 else w
                                        for w in engine.parse_station_workers(target_dict[st1])
                                    ]
                                    w_list2 = [
                                        swap_w1 if w == swap_w2 else w
                                        for w in engine.parse_station_workers(target_dict[st2])
                                    ]
                                    target_dict[st1] = "/".join(w_list1)
                                    target_dict[st2] = "/".join(w_list2)
                                elif st1 and not st2:
                                    w_list1 = [
                                        swap_w2 if w == swap_w1 else w
                                        for w in engine.parse_station_workers(target_dict[st1])
                                    ]
                                    target_dict[st1] = "/".join(w_list1)
                                elif st2 and not st1:
                                    w_list2 = [
                                        swap_w1 if w == swap_w2 else w
                                        for w in engine.parse_station_workers(target_dict[st2])
                                    ]
                                    target_dict[st2] = "/".join(w_list2)

                            _sync_schedule_state(res, rot1, rot2, team_leads, operators)
                            st.success(f"Swapped {swap_w1} and {swap_w2}!")
                            st.rerun()
                else:
                    st.caption("At least 2 present crew members are required to execute a swap.")

            with col_override:
                st.markdown("##### 🎯 Station Position Override")
                st.caption("Assign any operator to a station, or force one operator to cover multiple stations.")
                all_codes = engine.get_all_station_codes(stations_cfg)
                target_station = st.selectbox("Select Station Code:", options=all_codes, key="override_st_code")

                cur_r1 = rot1.get(target_station, "")
                cur_r2 = rot2.get(target_station, "")

                opts_r1 = ["— (Unstaffed)"] + ([cur_r1] if "/" in cur_r1 else []) + sorted(all_workers)
                opts_r2 = ["— (Unstaffed)"] + ([cur_r2] if "/" in cur_r2 else []) + sorted(all_workers)

                idx_r1 = opts_r1.index(cur_r1) if cur_r1 in opts_r1 else 0
                idx_r2 = opts_r2.index(cur_r2) if cur_r2 in opts_r2 else 0

                new_r1 = st.selectbox("1st Rotation Assignee:", options=opts_r1, index=idx_r1, key="over_r1")
                new_r2 = st.selectbox("2nd Rotation Assignee:", options=opts_r2, index=idx_r2, key="over_r2")

                if st.button("💾 Apply Station Override", type="secondary"):
                    rot1[target_station] = "" if new_r1 == "— (Unstaffed)" else new_r1
                    rot2[target_station] = "" if new_r2 == "— (Unstaffed)" else new_r2

                    _sync_schedule_state(res, rot1, rot2, team_leads, operators)
                    st.success(f"Updated station {target_station}!")
                    st.rerun()

        c1, c2 = st.columns(2)
        with c1:
            r1_leads = [disp(w) for w in res["rot1_leads"]]
            r2_leads = [disp(w) for w in res["rot2_leads"]]
            r1_float = [disp(w) for w in res["floating_leads_rot1"]]
            r2_float = [disp(w) for w in res["floating_leads_rot2"]]
            r1_unassigned = [disp(w) for w in res.get("unassigned_ops_rot1", [])]
            r2_unassigned = [disp(w) for w in res.get("unassigned_ops_rot2", [])]
            absent_disp = [disp(w) for w in res.get("absent_workers", absent)]

            st.markdown("##### 1st Rotation (Pre-Lunch)")
            st.write(f"- **Station Lead(s):** {', '.join(r1_leads) if r1_leads else 'None'}")
            st.write(f"- **Floating Lead(s):** {', '.join(r1_float) if r1_float else 'None'}")
            st.write(f"- **Unassigned Staff:** {', '.join(r1_unassigned) if r1_unassigned else 'None'}")

            st.markdown("##### 2nd Rotation (Post-Lunch)")
            st.write(f"- **Station Lead(s):** {', '.join(r2_leads) if r2_leads else 'None'}")
            st.write(f"- **Floating Lead(s):** {', '.join(r2_float) if r2_float else 'None'}")
            st.write(f"- **Unassigned Staff:** {', '.join(r2_unassigned) if r2_unassigned else 'None'}")

            st.markdown("##### Absences / Call-Offs")
            st.write(f"- **Absent Personnel:** {', '.join(absent_disp) if absent_disp else 'None'}")

        with c2:
            today_str = datetime.date.today().isoformat()
            if "last_excel_bytes" in st.session_state:
                st.download_button(
                    label="📥 Download Schedule as Excel (.xlsx)",
                    data=st.session_state["last_excel_bytes"],
                    file_name=f"Schedule_{today_str}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )

            if not st.session_state.get("history_committed", False):
                if st.button("✅ Commit Shift to Historical Exposure"):
                    engine.commit_shift_history(rot1, rot2)
                    st.session_state["history_committed"] = True
                    st.success("Shift exposure logged to data/history.json!")
            else:
                st.caption("Shift already committed to history.")

# ---------------------------------------------------------------------------
# TAB 2: TRAINING MATRIX & SKILLS EDITOR
# ---------------------------------------------------------------------------
with tab_skills:
    st.subheader("Interactive Crew Skills Matrix")
    st.markdown(
        "Edit qualifications directly in the grid below. Enter **2** for Certified, "
        "**3** for Trainer/Proficient, or **0** for Untrained."
    )

    crew = engine.load_crew()
    stations_cfg = engine.load_stations()
    all_codes = engine.get_all_station_codes(stations_cfg)

    matrix_rows = []
    for person in crew:
        row = {
            "First Name": person.get("first_name", ""),
            "Last Name": person.get("last_name", ""),
            "Role": person.get("role", "operator"),
        }
        for code in all_codes:
            row[code] = person.get("skills", {}).get(code, 0)
        matrix_rows.append(row)

    df_matrix = pd.DataFrame(matrix_rows)

    edited_df = st.data_editor(
        df_matrix,
        key="skills_editor",
        use_container_width=True,
        hide_index=True,
        column_config={
            "Role": st.column_config.SelectboxColumn(
                "Role", options=["operator", "team_lead"], required=True
            ),
        },
    )

    if st.button("💾 Save Training Matrix Changes"):
        updated_crew = []
        for _, r in edited_df.iterrows():
            skills = {}
            for code in all_codes:
                val = int(r[code]) if pd.notna(r[code]) else 0
                if val >= 2:
                    skills[code] = val
            updated_crew.append({
                "first_name": str(r["First Name"]).strip(),
                "last_name": str(r["Last Name"]).strip(),
                "role": str(r["Role"]).strip(),
                "skills": skills,
            })
        engine.save_crew(updated_crew)
        st.success("Crew training matrix successfully saved to data/crew.json!")

    col_add, col_remove = st.columns(2)

    with col_add:
        with st.expander("➕ Add New Team Member"):
            col_fn, col_ln, col_role = st.columns(3)
            with col_fn:
                new_fn = st.text_input("First Name")
            with col_ln:
                new_ln = st.text_input("Last Name")
            with col_role:
                new_role = st.selectbox("Role", ["operator", "team_lead"])

            if st.button("Add Worker"):
                if new_fn.strip():
                    crew.append({
                        "first_name": new_fn.strip(),
                        "last_name": new_ln.strip(),
                        "role": new_role,
                        "skills": {},
                    })
                    engine.save_crew(crew)
                    st.success(f"Added {new_fn} {new_ln} to roster! Refresh tab to edit qualifications.")
                    st.rerun()

    with col_remove:
        with st.expander("🗑️ Remove Team Member from Roster"):
            worker_names = [engine.get_full_name(p) for p in crew]
            worker_to_remove = st.selectbox(
                "Select Crew Member to Remove:",
                options=["-- Select Member --"] + worker_names,
                key="remove_worker_select",
            )

            if worker_to_remove != "-- Select Member --":
                st.warning(
                    f"Are you sure you want to permanently delete **{worker_to_remove}**? "
                    "This will remove their profile and all qualifications."
                )
                if st.button("🗑️ Confirm and Delete Worker", type="primary"):
                    updated_crew = [p for p in crew if engine.get_full_name(p) != worker_to_remove]
                    engine.save_crew(updated_crew)

                    settings_data = engine.load_settings()
                    settings_data["station_locks"] = [
                        lock for lock in settings_data.get("station_locks", [])
                        if lock.get("worker") != worker_to_remove
                    ]
                    settings_data["station_restrictions"] = [
                        restr for restr in settings_data.get("station_restrictions", [])
                        if restr.get("worker") != worker_to_remove
                    ]
                    settings_data["exempt_leads"] = [
                        lead for lead in settings_data.get("exempt_leads", [])
                        if lead != worker_to_remove
                    ]
                    settings_data["training_pairs"] = [
                        tp for tp in settings_data.get("training_pairs", [])
                        if tp.get("trainee") != worker_to_remove and tp.get("trainer") != worker_to_remove
                    ]
                    engine.save_settings(settings_data)

                    st.success(f"Removed {worker_to_remove} from roster and active settings.")
                    st.rerun()

# ---------------------------------------------------------------------------
# TAB 3: STATION & LINE LAYOUT EDITOR
# ---------------------------------------------------------------------------
with tab_stations:
    st.subheader("🏭 Station & Physical Line Layout Editor")
    st.markdown(
        "Configure physical line geometry, station pairings, staffing priority, "
        "and Excel export row coordinates."
    )

    current_stations = engine.load_stations()
    st_df = pd.DataFrame(current_stations)

    if "right" in st_df.columns:
        st_df["right"] = st_df["right"].fillna("")

    edited_stations = st.data_editor(
        st_df,
        key="stations_editor",
        use_container_width=True,
        num_rows="dynamic",
        column_config={
            "label": st.column_config.TextColumn("Area / Display Name", required=True),
            "left": st.column_config.TextColumn("Left Station Code", required=True),
            "right": st.column_config.TextColumn("Right Station Code (Blank if Single)"),
            "priority": st.column_config.SelectboxColumn(
                "Priority",
                options=["high", "standard", "low"],
                help=(
                    "'high' = Assigned up to 2 operators during a manpower surplus. "
                    "'standard' = Core 1-operator line station. "
                    "'low' = Dropped first when call-offs occur."
                ),
                required=True,
            ),
            "row": st.column_config.NumberColumn("Excel Template Row", min_value=1, max_value=100, step=1),
        },
    )

    if st.button("💾 Save Line Layout Changes", type="primary"):
        new_cfg = []
        seen_codes = set()
        has_error = False

        for _, r in edited_stations.iterrows():
            label = str(r.get("label", "")).strip()
            left = str(r.get("left", "")).strip()
            right = str(r.get("right", "")).strip() if pd.notna(r.get("right")) else ""
            priority = str(r.get("priority", "standard")).strip().lower()
            row_idx = int(r.get("row", 3))

            if not label or not left:
                continue

            if left in seen_codes:
                st.error(f"Duplicate station code detected: '{left}'")
                has_error = True
                break
            seen_codes.add(left)

            if right:
                if right in seen_codes:
                    st.error(f"Duplicate station code detected: '{right}'")
                    has_error = True
                    break
                seen_codes.add(right)

            new_cfg.append({
                "label": label,
                "left": left,
                "right": right if right else None,
                "priority": priority,
                "row": row_idx,
            })

        if not has_error and new_cfg:
            engine.save_stations(new_cfg)
            st.success(f"Successfully saved {len(new_cfg)} stations to data/stations.json!")
            st.rerun()

    st.divider()

    with st.expander("➕ Add New Station / Area to Line"):
        c_lbl, c_l, c_r, c_prio, c_row = st.columns([2, 1.5, 1.5, 1.5, 1])
        with c_lbl:
            add_lbl = st.text_input("Station Label", placeholder="e.g. Subassembly 1")
        with c_l:
            add_left = st.text_input("Left / Single Code", placeholder="e.g. SA1-L")
        with c_r:
            add_right = st.text_input("Right Code (Optional)", placeholder="e.g. SA1-R")
        with c_prio:
            add_prio = st.selectbox("Staffing Priority", ["standard", "high", "low"])
        with c_row:
            default_row = max([s.get("row", 11) for s in current_stations], default=11) + 1
            add_row = st.number_input("Excel Row", min_value=1, max_value=100, value=default_row)

        if st.button("Add Station to Line"):
            if add_lbl.strip() and add_left.strip():
                current_stations.append({
                    "label": add_lbl.strip(),
                    "left": add_left.strip(),
                    "right": add_right.strip() if add_right.strip() else None,
                    "priority": add_prio,
                    "row": int(add_row),
                })
                engine.save_stations(current_stations)
                st.success(f"Added station '{add_lbl}' to line layout! Updating other tabs...")
                st.rerun()
            else:
                st.error("Station Label and Left Station Code are required.")

# ---------------------------------------------------------------------------
# TAB 4: EXPOSURE HISTORY & ANALYTICS
# ---------------------------------------------------------------------------
with tab_history:
    st.subheader("Historical Shift Exposure (Past Station Assignments)")
    st.markdown("Shows cumulative shifts each operator has spent at each station.")

    history = engine.load_history()
    stations_cfg = engine.load_stations()
    all_codes = engine.get_all_station_codes(stations_cfg)
    crew = engine.load_crew()

    hist_rows = []
    for p in crew:
        full_name = engine.get_full_name(p)
        row = {
            "First Name": p.get("first_name", ""),
            "Last Name": p.get("last_name", ""),
            "Role": p.get("role", "operator"),
        }
        w_hist = history.get(full_name, {})
        for code in all_codes:
            row[code] = w_hist.get(code, 0.0)
        hist_rows.append(row)

    df_hist = pd.DataFrame(hist_rows)

    try:
        st.dataframe(
            df_hist.style.background_gradient(cmap="Blues", subset=all_codes),
            use_container_width=True,
        )
    except Exception:
        st.dataframe(df_hist, use_container_width=True)

    if st.button("⚠️ Reset All Shift Exposure Counts to 0"):
        engine.save_history({})
        st.warning("All cumulative shift counters have been cleared.")
        st.rerun()

# ---------------------------------------------------------------------------
# TAB 5: ADVANCED SETTINGS
# ---------------------------------------------------------------------------
with tab_settings:
    st.subheader("⚙️ Dispatch Rules & Operational Settings")
    settings = engine.load_settings()
    crew = engine.load_crew()
    stations_cfg = engine.load_stations()

    all_worker_names = [engine.get_full_name(p) for p in crew]
    all_station_codes = engine.get_all_station_codes(stations_cfg)
    lead_names = [engine.get_full_name(p) for p in crew if p.get("role") == "team_lead"]

    # 1. Multi-Pass Retries
    st.markdown("#### 🔄 Conflict Resolution Passes (Auto-Retries)")
    max_retries = st.slider(
        "Max Schedule Generation Passes:",
        min_value=1,
        max_value=10,
        value=settings.get("max_retries", 5),
        help="Maximum solver passes to eliminate repeat or mirror assignments.",
    )

    # 2. Station Locks
    st.markdown("#### 🔒 Forced Station Locks (Pinning)")
    locks_df = pd.DataFrame(settings.get("station_locks", []))
    if locks_df.empty:
        locks_df = pd.DataFrame(columns=["worker", "station", "rotation"])

    edited_locks = st.data_editor(
        locks_df,
        key="locks_editor",
        num_rows="dynamic",
        use_container_width=True,
        column_config={
            "worker": st.column_config.SelectboxColumn("Operator", options=all_worker_names, required=True),
            "station": st.column_config.SelectboxColumn("Station", options=all_station_codes, required=True),
            "rotation": st.column_config.SelectboxColumn(
                "Rotation", options=["Both", "Rotation 1", "Rotation 2"], required=True
            ),
        },
    )

    # 3. Station Restrictions
    st.markdown("#### 🚫 Station Restrictions (Blacklist)")
    restr_df = pd.DataFrame(settings.get("station_restrictions", []))
    if restr_df.empty:
        restr_df = pd.DataFrame(columns=["worker", "station", "rotation"])

    edited_restr = st.data_editor(
        restr_df,
        key="restrictions_editor",
        num_rows="dynamic",
        use_container_width=True,
        column_config={
            "worker": st.column_config.SelectboxColumn("Operator", options=all_worker_names, required=True),
            "station": st.column_config.SelectboxColumn("Station", options=all_station_codes, required=True),
            "rotation": st.column_config.SelectboxColumn(
                "Rotation", options=["Both", "Rotation 1", "Rotation 2"], required=True
            ),
        },
    )

    # 4. Paired Training Configuration
    st.markdown("#### 🧑‍🏫 Paired Training Assignments (Trainee / Trainer)")
    st.caption("Pair a Trainee and Trainer at a station. Format displays as 'Trainee/Trainer'.")
    training_df = pd.DataFrame(settings.get("training_pairs", []))
    if training_df.empty:
        training_df = pd.DataFrame(columns=["station", "trainee", "trainer", "rotation"])

    edited_training = st.data_editor(
        training_df,
        key="training_editor",
        num_rows="dynamic",
        use_container_width=True,
        column_config={
            "station": st.column_config.SelectboxColumn("Station", options=all_station_codes, required=True),
            "trainee": st.column_config.SelectboxColumn("Trainee", options=all_worker_names, required=True),
            "trainer": st.column_config.SelectboxColumn("Trainer", options=all_worker_names, required=True),
            "rotation": st.column_config.SelectboxColumn(
                "Rotation", options=["Both", "Rotation 1", "Rotation 2"], required=True
            ),
        },
    )

    # 5. Team Lead Exemptions
    st.markdown("#### 🛡️ Team Lead Exemptions")
    exempt_leads = st.multiselect(
        "Exempt Leads from Station Work:",
        options=lead_names,
        default=[ld for ld in settings.get("exempt_leads", []) if ld in lead_names],
    )

    # 6. Ergonomics & Fatigue Management
    st.markdown("#### ⚡ Ergonomics & Fatigue Management")
    configured_heavy = [s for s in settings.get("heavy_stations", []) if s in all_station_codes]
    heavy_stations = st.multiselect(
        "Designate High-Physical-Load / Heavy Stations:",
        options=all_station_codes,
        default=configured_heavy,
    )
    enforce_ergo = st.toggle(
        "Prevent Back-to-Back Heavy Stations Across Lunch",
        value=settings.get("enforce_ergonomic_rotation", True),
    )

   # In Tab 5 locks_editor & training_editor column_config, you can also order options as:
    # options=["Rotation 1", "Rotation 2", "Both"]

    if st.button("💾 Save All Advanced Settings", type="primary"):
        if not edited_training.empty:
            edited_training["rotation"] = edited_training["rotation"].fillna("Rotation 1")
        clean_training = edited_training.dropna(subset=["station", "trainee", "trainer"]).to_dict(orient="records")
        clean_training = [tp for tp in clean_training if tp["trainee"] != tp["trainer"]]

        if not edited_locks.empty:
            edited_locks["rotation"] = edited_locks["rotation"].fillna("Rotation 1")
        clean_locks = edited_locks.dropna(subset=["worker", "station"]).to_dict(orient="records")

        if not edited_restr.empty:
            edited_restr["rotation"] = edited_restr["rotation"].fillna("Both")
        clean_restr = edited_restr.dropna(subset=["worker", "station"]).to_dict(orient="records")

        updated_settings = {
            "max_retries": int(max_retries),
            "station_locks": clean_locks,
            "station_restrictions": clean_restr,
            "training_pairs": clean_training,
            "exempt_leads": exempt_leads,
            "heavy_stations": heavy_stations,
            "enforce_ergonomic_rotation": enforce_ergo,
        }
        engine.save_settings(updated_settings)
        st.success("Advanced settings saved to data/settings.json!")
        st.rerun()