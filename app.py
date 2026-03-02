import io
import json

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from scheduler import DAYS, SLOT_KEYS, TIMINGS, generate_schedule

# ==========================================
# CONFIGURATION
# ==========================================
st.set_page_config(
    page_title="Atria MCA Scheduler",
    layout="wide",
    page_icon="📅"
)

# Initialize session state
_defaults = {
    'sections': ['Section A'],
    'faculty': [],
    'subjects': [],
    'lab_groups': [],
    'electives': [],
    'activities': [],
    'unavailable_slots': [],
    'temp_elec_subs': [],
    'last_results': None,
    'last_workload': None,
}
for _k, _v in _defaults.items():
    if _k not in st.session_state:
        st.session_state[_k] = _v


# ==========================================
# TEMPLATE GENERATORS
# ==========================================
def _to_excel(df: pd.DataFrame) -> bytes:
    buf = io.BytesIO()
    df.to_excel(buf, index=False)
    return buf.getvalue()


def make_faculty_template() -> bytes:
    return _to_excel(pd.DataFrame({
        'Name': ['Prof. Ramesh Kumar', 'Dr. Anita Sharma', 'Prof. Sunil Verma']
    }))


def make_subjects_template() -> bytes:
    return _to_excel(pd.DataFrame({
        'Section':  ['Section A', 'Section A', 'Section B'],
        'Subject':  ['Data Structures', 'Algorithms', 'DBMS'],
        'Faculty':  ['Prof. Ramesh Kumar', 'Dr. Anita Sharma', 'Prof. Ramesh Kumar'],
        'Sessions': [4, 3, 4],
    }))


def make_labs_template() -> bytes:
    return _to_excel(pd.DataFrame({
        'Section':     ['Section A', 'Section B'],
        'Lab Name':    ['Python Lab', 'Python Lab'],
        'Sessions':    [1, 1],
        'Duration':    [2, 2],
        'Batch 1':     ['Prof. Ramesh Kumar', 'Prof. Ramesh Kumar'],
        'Batch 2':     ['Dr. Anita Sharma', 'Dr. Anita Sharma'],
        'Batch 3':     ['', ''],
        'Is Parallel': ['True', 'True'],
    }))


def make_electives_template() -> bytes:
    return _to_excel(pd.DataFrame({
        'Section':      ['Section A', 'Section A', 'Section B', 'Section B'],
        'Group Name':   ['Elective 1', 'Elective 1', 'Elective 1', 'Elective 1'],
        'Sessions':     [3, 3, 3, 3],
        'Subject Name': ['Machine Learning', 'Deep Learning', 'Machine Learning', 'Deep Learning'],
        'Faculty':      ['Prof. Ramesh Kumar', 'Dr. Anita Sharma', 'Prof. Ramesh Kumar', 'Dr. Anita Sharma'],
        'Is Global':    ['True', 'True', 'True', 'True'],
    }))


def make_activities_template() -> bytes:
    return _to_excel(pd.DataFrame({
        'Section':  ['Section A', 'Section B'],
        'Activity': ['Mentoring', 'Library'],
        'Faculty':  ['Prof. Ramesh Kumar', 'No Faculty'],
        'Duration': [1, 1],
        'Sessions': [1, 1],
    }))


def make_blocking_template() -> bytes:
    slot_list = list(TIMINGS.values())
    return _to_excel(pd.DataFrame({
        'Faculty': ['Prof. Ramesh Kumar', 'Dr. Anita Sharma'],
        'Day':     ['Mon', 'Fri'],
        'Slot':    [slot_list[0], slot_list[4]],
    }))


# ==========================================
# EXCEL EXPORT WITH COLORS
# ==========================================
_CELL_COLORS = {
    'academic':   'DDEEFF',
    'lab':        'D5F5E3',
    'elective':   'FFF9C4',
    'activity':   'FDECEA',
    'empty':      'F8F9FA',
    'header':     '2C3E50',
    'day_header': '34495E',
}
_THIN = Side(style='thin', color='CCCCCC')
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)


def _cell_type(val: str) -> str:
    if not val:
        return 'empty'
    if val.startswith('🔬'):
        return 'lab'
    if val.startswith('★'):
        return 'elective'
    if val.startswith('🛑'):
        return 'activity'
    return 'academic'


def export_timetable_excel(results: dict) -> bytes:
    wb = Workbook()
    wb.remove(wb.active)

    for sec, df in results.items():
        ws = wb.create_sheet(title=sec[:31])

        # Column A header
        c = ws.cell(1, 1, 'Day')
        c.font = Font(bold=True, color='FFFFFF')
        c.fill = PatternFill('solid', fgColor=_CELL_COLORS['header'])
        c.alignment = Alignment(horizontal='center', vertical='center')
        c.border = _BORDER
        ws.column_dimensions['A'].width = 8

        for col_i, col_name in enumerate(df.columns, 2):
            c = ws.cell(1, col_i, col_name)
            c.font = Font(bold=True, color='FFFFFF', size=9)
            c.fill = PatternFill('solid', fgColor=_CELL_COLORS['header'])
            c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            c.border = _BORDER
            ws.column_dimensions[get_column_letter(col_i)].width = 22

        ws.row_dimensions[1].height = 32

        for row_i, (day, row) in enumerate(df.iterrows(), 2):
            c = ws.cell(row_i, 1, day)
            c.font = Font(bold=True, color='FFFFFF')
            c.fill = PatternFill('solid', fgColor=_CELL_COLORS['day_header'])
            c.alignment = Alignment(horizontal='center', vertical='center')
            c.border = _BORDER
            ws.row_dimensions[row_i].height = 60

            for col_i, val in enumerate(row, 2):
                c = ws.cell(row_i, col_i, str(val) if val else '')
                c.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center')
                c.border = _BORDER
                c.fill = PatternFill('solid', fgColor=_CELL_COLORS[_cell_type(str(val))])

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ==========================================
# COLOR-CODED DATAFRAME STYLING
# ==========================================
def _style_cell(val):
    ctype = _cell_type(str(val))
    color_map = {
        'empty':    'background-color:#f8f9fa; color:#aaaaaa',
        'lab':      'background-color:#d5f5e3; color:#1a5276; font-weight:bold',
        'elective': 'background-color:#fff9c4; color:#7d6608; font-weight:bold',
        'activity': 'background-color:#fdecea; color:#922b21; font-weight:bold',
        'academic': 'background-color:#ddeeff; color:#154360',
    }
    return color_map.get(ctype, '')


def style_timetable(df: pd.DataFrame):
    return (
        df.style
        .map(_style_cell)
        .set_properties(**{'white-space': 'pre-wrap', 'font-size': '13px', 'text-align': 'center'})
    )


# ==========================================
# WORKLOAD REPORT
# ==========================================
def show_workload(workload: dict, faculty: list):
    st.subheader("Faculty Workload Summary")
    if not workload:
        st.info("No workload data available.")
        return

    rows = []
    for f in faculty:
        row = {'Faculty': f}
        total = 0
        for d in DAYS:
            hrs = workload.get(f, {}).get(d, 0)
            row[d] = hrs
            total += hrs
        row['Total/Week'] = total
        rows.append(row)

    wdf = pd.DataFrame(rows).set_index('Faculty')

    def _wl_color(val):
        if not isinstance(val, (int, float)):
            return ''
        if val == 0:
            return 'background-color:#f8f9fa'
        if val <= 2:
            return 'background-color:#d5f5e3'
        if val <= 4:
            return 'background-color:#fff9c4'
        return 'background-color:#fdecea'

    st.dataframe(wdf.style.map(_wl_color), use_container_width=True)

    buf = io.BytesIO()
    wdf.to_excel(buf)
    st.download_button(
        "📥 Download Workload Report (Excel)",
        buf.getvalue(),
        "workload_report.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="dl_workload"
    )


# ==========================================
# FACULTY TIMETABLE VIEW
# ==========================================
def show_faculty_view(results: dict, faculty: list):
    st.subheader("Faculty Timetable View")
    if not faculty:
        st.info("No faculty configured.")
        return

    selected = st.selectbox("Select Faculty", faculty, key="fac_view_sel")
    fac_grid = [['' for _ in SLOT_KEYS] for _ in DAYS]

    for sec, df in results.items():
        for day_idx in range(len(DAYS)):
            for col_idx in range(len(SLOT_KEYS)):
                cell = df.iloc[day_idx, col_idx]
                if cell and selected in str(cell):
                    entry = f"[{sec}] {cell}"
                    if fac_grid[day_idx][col_idx]:
                        fac_grid[day_idx][col_idx] += f"\n{entry}"
                    else:
                        fac_grid[day_idx][col_idx] = entry

    fac_df = pd.DataFrame(
        fac_grid,
        index=DAYS,
        columns=[TIMINGS[i] for i in sorted(TIMINGS.keys())]
    )
    st.dataframe(style_timetable(fac_df), use_container_width=True, height=400)


# ==========================================
# SAVE / LOAD CONFIGURATION
# ==========================================
def get_config() -> dict:
    return {k: st.session_state[k] for k in
            ['sections', 'faculty', 'subjects', 'lab_groups', 'electives', 'activities', 'unavailable_slots']}


def load_config(cfg: dict):
    for k in ['sections', 'faculty', 'subjects', 'lab_groups', 'electives', 'activities', 'unavailable_slots']:
        if k in cfg:
            st.session_state[k] = cfg[k]


# ==========================================
# SIDEBAR
# ==========================================
st.sidebar.title("🛠 Atria Scheduler")

# --- Sections ---
with st.sidebar.expander("📂 Manage Sections", expanded=True):
    new_sec = st.text_input("New Section Name", key="new_sec_input")
    if st.button("Add Section", key="btn_add_sec"):
        if not new_sec.strip():
            st.error("Section name cannot be empty.")
        elif new_sec.strip() in st.session_state.sections:
            st.warning("Section already exists.")
        else:
            st.session_state.sections.append(new_sec.strip())
            st.rerun()
    st.write("Active:")
    for _s in st.session_state.sections:
        c1, c2 = st.columns([3, 1])
        c1.text(_s)
        if len(st.session_state.sections) > 1 and c2.button("X", key=f"del_sec_{_s}"):
            st.session_state.sections.remove(_s)
            st.rerun()

# --- Save / Load ---
with st.sidebar.expander("💾 Save / Load Configuration"):
    st.download_button(
        "⬇ Download Config (JSON)",
        json.dumps(get_config(), indent=2).encode(),
        "scheduler_config.json",
        "application/json",
        key="dl_cfg"
    )
    up_cfg = st.file_uploader("⬆ Load Config (JSON)", type=['json'], key="cfg_upload")
    if up_cfg:
        try:
            cfg_data = json.loads(up_cfg.read())
            if st.button("Apply Config", key="btn_apply_cfg"):
                load_config(cfg_data)
                st.success("Configuration loaded!")
                st.rerun()
        except Exception as e:
            st.error(f"Invalid config file: {e}")

if st.sidebar.button("⚠️ Reset All Data"):
    st.session_state.clear()
    st.rerun()

# ---- Tabs ----
tab_fac, tab_sub, tab_lab, tab_elec, tab_act, tab_block = st.sidebar.tabs(
    ["Faculty", "Subjects", "Labs", "Electives", "Activities", "Blocking"]
)

# ==========================================
# FACULTY TAB
# ==========================================
with tab_fac:
    st.write("**Manage Faculty**")
    new_f = st.text_input("Name", key="new_fac_input")
    if st.button("Add Manual", key="btn_add_fac"):
        name = new_f.strip()
        if not name:
            st.error("Name cannot be empty.")
        elif name in st.session_state.faculty:
            st.warning("Faculty already exists.")
        else:
            st.session_state.faculty.append(name)
            st.rerun()

    st.download_button(
        "📥 Download Template",
        make_faculty_template(),
        "faculty_template.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="dl_fac_tpl"
    )

    up_fac = st.file_uploader("Upload CSV / Excel", type=['xlsx', 'csv'], key="fac_upload")
    if up_fac:
        try:
            up_fac.seek(0)
            df_fac = pd.read_csv(up_fac) if up_fac.name.endswith('csv') else pd.read_excel(up_fac)
            col = df_fac['Name'] if 'Name' in df_fac.columns else df_fac.iloc[:, 0]
            names = [str(n).strip() for n in col.dropna().tolist()]
            st.caption(f"{len(names)} names found in file")
            if st.button(f"Import {len(names)} Names", key="btn_import_fac"):
                added = 0
                for n in names:
                    if n and n not in st.session_state.faculty:
                        st.session_state.faculty.append(n)
                        added += 1
                st.success(f"Imported {added} new faculty members.")
                st.rerun()
        except Exception as e:
            st.error(f"Error reading file: {e}")

    if st.session_state.faculty:
        st.divider()
        mode_fac = st.radio("Mode", ["View", "Delete"], key="fac_mode", horizontal=True)
        for i, f in enumerate(st.session_state.faculty):
            c1, c2 = st.columns([3, 1])
            c1.text(f)
            if mode_fac == "Delete" and c2.button("X", key=f"del_fac_{i}"):
                st.session_state.faculty.pop(i)
                st.rerun()

# ==========================================
# SUBJECTS TAB
# ==========================================
with tab_sub:
    mode_sub = st.radio("Mode", ["Add", "Bulk Import", "Edit / Delete"], key="sub_mode", horizontal=True)

    if mode_sub == "Add":
        with st.form("form_add_sub"):
            sec = st.selectbox("Section", st.session_state.sections, key="sub_sec")
            n = st.text_input("Subject Name", key="sub_name")
            f = st.selectbox("Faculty", ["-- Select --"] + st.session_state.faculty, key="sub_fac")
            c = st.slider("Sessions / Week", 1, 5, 4, key="sub_sess")
            if st.form_submit_button("Add Subject"):
                if not n.strip():
                    st.error("Subject name is required.")
                elif f == "-- Select --":
                    st.error("Please select a faculty member.")
                else:
                    st.session_state.subjects.append(
                        {'section': sec, 'name': n.strip(), 'fac': f, 'sessions': c}
                    )
                    st.rerun()

    elif mode_sub == "Bulk Import":
        st.download_button(
            "📥 Download Template",
            make_subjects_template(),
            "subjects_template.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="dl_sub_tpl"
        )
        up_sub = st.file_uploader("Upload CSV / Excel", type=['xlsx', 'csv'], key="sub_upload")
        if up_sub:
            try:
                up_sub.seek(0)
                sdf = pd.read_csv(up_sub) if up_sub.name.endswith('csv') else pd.read_excel(up_sub)
                sdf.columns = [c.strip().lower().replace(' ', '_') for c in sdf.columns]
                st.dataframe(sdf.head(5))
                if st.button(f"Import {len(sdf)} Subjects", key="btn_imp_sub"):
                    count = 0
                    for _, row in sdf.iterrows():
                        name_v = str(row.get('subject', row.get('name', ''))).strip()
                        fac_v  = str(row.get('faculty', row.get('fac', ''))).strip()
                        sec_v  = str(row.get('section', st.session_state.sections[0])).strip()
                        sess_v = int(row.get('sessions', 4))
                        if name_v and fac_v:
                            st.session_state.subjects.append(
                                {'section': sec_v, 'name': name_v, 'fac': fac_v, 'sessions': sess_v}
                            )
                            count += 1
                    st.success(f"Imported {count} subjects!")
                    st.rerun()
            except Exception as e:
                st.error(f"Error: {e}")

    else:  # Edit / Delete
        if not st.session_state.subjects:
            st.info("No subjects added yet.")
        else:
            if st.button("Clear All Subjects", key="clr_sub"):
                st.session_state.subjects = []
                st.rerun()
            for i, sub in enumerate(st.session_state.subjects):
                with st.expander(f"[{sub['section']}] {sub['name']}"):
                    with st.form(f"edit_sub_{i}"):
                        new_n = st.text_input("Name", value=sub['name'], key=f"esn_{i}")
                        opts = ["-- Select --"] + st.session_state.faculty
                        def_idx = opts.index(sub['fac']) if sub['fac'] in opts else 0
                        new_f = st.selectbox("Faculty", opts, index=def_idx, key=f"esf_{i}")
                        new_s = st.slider("Sessions", 1, 5, sub['sessions'], key=f"ess_{i}")
                        col1, col2 = st.columns(2)
                        if col1.form_submit_button("Save"):
                            st.session_state.subjects[i] = {
                                **sub, 'name': new_n.strip(), 'fac': new_f, 'sessions': new_s
                            }
                            st.rerun()
                        if col2.form_submit_button("Delete"):
                            st.session_state.subjects.pop(i)
                            st.rerun()

# ==========================================
# LABS TAB
# ==========================================
with tab_lab:
    mode_lab = st.radio("Mode", ["Add", "Bulk Import", "Delete"], key="l_mode", horizontal=True)

    if mode_lab == "Add":
        with st.expander("Add Lab Session", expanded=True):
            is_par = st.checkbox("Run Parallel across ALL sections?", key="l_par")
            if not is_par:
                sec = st.selectbox("Section", st.session_state.sections, key="ls_add")
            else:
                st.caption("Applies to: " + ", ".join(st.session_state.sections))
            lg_name = st.text_input("Lab Name", key="lg_name_add")
            c1, c2 = st.columns(2)
            lg_sess = c1.slider("Sessions / Week", 1, 3, 1, key="lgs_add")
            lg_dur  = c2.slider("Duration (hrs)", 1, 4, 2, key="lgd_add")
            num_b = st.number_input("Number of Batches", 1, 6, 3, key="num_batches_ui")
            batch_facs = {}
            cols = st.columns(int(num_b))
            for i in range(int(num_b)):
                with cols[i]:
                    f_sel = st.selectbox(
                        f"B{i+1}", ["-- Select --"] + st.session_state.faculty, key=f"fb_{i}"
                    )
                    if f_sel != "-- Select --":
                        batch_facs[f'fac_b{i+1}'] = f_sel
            if st.button("Save Lab", key="btn_save_lab"):
                if not lg_name.strip():
                    st.error("Lab name is required.")
                elif not batch_facs:
                    st.error("Select at least one batch faculty.")
                else:
                    targets = st.session_state.sections if is_par else [sec]
                    for t in targets:
                        lab = {'section': t, 'group_name': lg_name.strip(),
                               'sessions': lg_sess, 'dur': lg_dur, 'is_parallel': is_par}
                        lab.update(batch_facs)
                        st.session_state.lab_groups.append(lab)
                    st.rerun()

    elif mode_lab == "Bulk Import":
        st.download_button(
            "📥 Download Template",
            make_labs_template(),
            "labs_template.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="dl_lab_tpl"
        )
        up_lab = st.file_uploader("Upload CSV / Excel", type=['xlsx', 'csv'], key="lab_up")
        if up_lab:
            try:
                up_lab.seek(0)
                ldf = pd.read_csv(up_lab) if up_lab.name.endswith('csv') else pd.read_excel(up_lab)
                ldf.columns = [c.strip().lower().replace(' ', '_') for c in ldf.columns]
                st.dataframe(ldf.head(5))
                if st.button(f"Import {len(ldf)} Labs", key="btn_imp_lab"):
                    count = 0
                    for _, row in ldf.iterrows():
                        sec_v  = str(row.get('section', 'Section A')).strip()
                        name_v = str(row.get('lab_name', 'Lab')).strip()
                        sess_v = int(row.get('sessions', 1))
                        dur_v  = int(row.get('duration', 2))
                        par_v  = str(row.get('is_parallel', 'False')).lower() in ['true', 'yes', '1']
                        lab = {'section': sec_v, 'group_name': name_v,
                               'sessions': sess_v, 'dur': dur_v, 'is_parallel': par_v}
                        for i in range(1, 10):
                            bv = str(row.get(f'batch_{i}', '')).strip()
                            if bv.lower() not in ['nan', 'none', '']:
                                lab[f'fac_b{i}'] = bv
                        st.session_state.lab_groups.append(lab)
                        count += 1
                    st.success(f"Imported {count} labs!")
                    st.rerun()
            except Exception as e:
                st.error(f"Error: {e}")

    else:  # Delete
        if not st.session_state.lab_groups:
            st.info("No labs added yet.")
        else:
            for i, lg in enumerate(st.session_state.lab_groups):
                c1, c2 = st.columns([3, 1])
                n_batches = sum(1 for k in lg if k.startswith('fac_b'))
                par_txt = " [PARALLEL]" if lg.get('is_parallel') else ""
                c1.write(f"**[{lg['section']}] {lg['group_name']}** ({n_batches} batches){par_txt}")
                if c2.button("Del", key=f"del_lg_{i}"):
                    st.session_state.lab_groups.pop(i)
                    st.rerun()

# ==========================================
# ELECTIVES TAB
# ==========================================
with tab_elec:
    mode_elec = st.radio("Mode", ["Add", "Bulk Import", "Delete"], key="e_mode", horizontal=True)

    if mode_elec == "Add":
        with st.expander("Add Elective Group", expanded=True):
            is_global = st.checkbox("Apply to ALL Sections?", key="e_glob")
            if not is_global:
                sec = st.selectbox("Section", st.session_state.sections, key="es_add")
            else:
                st.caption("Applies to: " + ", ".join(st.session_state.sections))
            gn = st.text_input("Group Name", key="egn_add")
            gs = st.slider("Sessions / Week", 1, 4, 3, key="egs_add")
            c1, c2 = st.columns(2)
            sn = c1.text_input("Subject Name", key="esn_add")
            sf = c2.selectbox("Faculty", ["-- Select --"] + st.session_state.faculty, key="esf_add")
            if st.button("Add Sub-Subject", key="btn_add_subelec"):
                if not sn.strip():
                    st.error("Subject name required.")
                elif sf == "-- Select --":
                    st.error("Select a faculty member.")
                else:
                    st.session_state.temp_elec_subs.append({'name': sn.strip(), 'fac': sf})
            for _sub in st.session_state.temp_elec_subs:
                st.caption(f"- {_sub['name']} ({_sub['fac']})")
            col1, col2 = st.columns(2)
            if col1.button("Save Group", key="btn_save_elec"):
                if not gn.strip():
                    st.error("Group name required.")
                elif not st.session_state.temp_elec_subs:
                    st.error("Add at least one subject.")
                else:
                    targets = st.session_state.sections if is_global else [sec]
                    for t in targets:
                        st.session_state.electives.append({
                            'section': t, 'group_name': gn.strip(),
                            'sessions': gs, 'subs': list(st.session_state.temp_elec_subs)
                        })
                    st.session_state.temp_elec_subs = []
                    st.rerun()
            if col2.button("Clear Subjects", key="btn_clr_elec_subs"):
                st.session_state.temp_elec_subs = []
                st.rerun()

    elif mode_elec == "Bulk Import":
        st.download_button(
            "📥 Download Template",
            make_electives_template(),
            "electives_template.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="dl_elec_tpl"
        )
        st.caption("Each row = one sub-subject. Rows with the same Section + Group Name are grouped together.")
        up_elec = st.file_uploader("Upload CSV / Excel", type=['xlsx', 'csv'], key="elec_upload")
        if up_elec:
            try:
                up_elec.seek(0)
                edf = pd.read_csv(up_elec) if up_elec.name.endswith('csv') else pd.read_excel(up_elec)
                edf.columns = [c.strip().lower().replace(' ', '_') for c in edf.columns]
                st.dataframe(edf.head(5))
                if st.button("Import Electives", key="btn_imp_elec"):
                    grouped: dict = {}
                    for _, row in edf.iterrows():
                        sec_v  = str(row.get('section', st.session_state.sections[0])).strip()
                        grp_v  = str(row.get('group_name', 'Elective')).strip()
                        sess_v = int(row.get('sessions', 3))
                        subj_v = str(row.get('subject_name', row.get('subject', ''))).strip()
                        fac_v  = str(row.get('faculty', row.get('fac', ''))).strip()
                        key = (sec_v, grp_v, sess_v)
                        if key not in grouped:
                            grouped[key] = []
                        if subj_v and fac_v:
                            grouped[key].append({'name': subj_v, 'fac': fac_v})
                    for (sec_v, grp_v, sess_v), subs in grouped.items():
                        st.session_state.electives.append(
                            {'section': sec_v, 'group_name': grp_v, 'sessions': sess_v, 'subs': subs}
                        )
                    st.success(f"Imported {len(grouped)} elective groups!")
                    st.rerun()
            except Exception as e:
                st.error(f"Error: {e}")

    else:  # Delete
        if not st.session_state.electives:
            st.info("No electives added yet.")
        else:
            for i, el in enumerate(st.session_state.electives):
                c1, c2 = st.columns([3, 1])
                c1.write(f"**[{el['section']}] {el['group_name']}**")
                if c2.button("Del", key=f"del_el_{i}"):
                    st.session_state.electives.pop(i)
                    st.rerun()

# ==========================================
# ACTIVITIES TAB
# ==========================================
with tab_act:
    mode_act = st.radio("Mode", ["Add", "Bulk Import", "Delete"], key="act_mode", horizontal=True)

    if mode_act == "Add":
        with st.form("form_add_act"):
            sec = st.selectbox("Section", st.session_state.sections, key="as")
            n   = st.selectbox("Type", ["Mentoring", "Library", "Skill Dev", "Project", "Other"])
            f   = st.selectbox("Faculty", ["No Faculty"] + st.session_state.faculty, key="af")
            d   = st.slider("Duration (hrs)", 1, 3, 1, key="ad")
            c   = st.slider("Frequency / Week", 1, 3, 1, key="ac")
            if st.form_submit_button("Add Activity"):
                st.session_state.activities.append(
                    {'section': sec, 'name': n, 'fac': f, 'sessions': c, 'dur': d}
                )
                st.rerun()

    elif mode_act == "Bulk Import":
        st.download_button(
            "📥 Download Template",
            make_activities_template(),
            "activities_template.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="dl_act_tpl"
        )
        up_act = st.file_uploader("Upload CSV / Excel", type=['xlsx', 'csv'], key="act_upload")
        if up_act:
            try:
                up_act.seek(0)
                adf = pd.read_csv(up_act) if up_act.name.endswith('csv') else pd.read_excel(up_act)
                adf.columns = [c.strip().lower().replace(' ', '_') for c in adf.columns]
                st.dataframe(adf.head(5))
                if st.button(f"Import {len(adf)} Activities", key="btn_imp_act"):
                    count = 0
                    for _, row in adf.iterrows():
                        st.session_state.activities.append({
                            'section':  str(row.get('section', st.session_state.sections[0])).strip(),
                            'name':     str(row.get('activity', row.get('name', 'Activity'))).strip(),
                            'fac':      str(row.get('faculty', row.get('fac', 'No Faculty'))).strip(),
                            'sessions': int(row.get('sessions', 1)),
                            'dur':      int(row.get('duration', 1)),
                        })
                        count += 1
                    st.success(f"Imported {count} activities!")
                    st.rerun()
            except Exception as e:
                st.error(f"Error: {e}")

    else:  # Delete
        if not st.session_state.activities:
            st.info("No activities added yet.")
        else:
            if st.button("Clear All", key="clr_act"):
                st.session_state.activities = []
                st.rerun()
            for i, act in enumerate(st.session_state.activities):
                c1, c2 = st.columns([3, 1])
                c1.write(f"**[{act['section']}] {act['name']}** — {act['fac']} | {act['dur']}hr × {act['sessions']}/wk")
                if c2.button("Del", key=f"del_act_{i}"):
                    st.session_state.activities.pop(i)
                    st.rerun()

# ==========================================
# BLOCKING TAB
# ==========================================
with tab_block:
    st.write("**Block Faculty Time Slots**")
    st.download_button(
        "📥 Download Template",
        make_blocking_template(),
        "blocking_template.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="dl_blk_tpl"
    )

    up_blk = st.file_uploader("Bulk Import Blocks", type=['xlsx', 'csv'], key="block_upload")
    if up_blk:
        try:
            up_blk.seek(0)
            bdf = pd.read_csv(up_blk) if up_blk.name.endswith('csv') else pd.read_excel(up_blk)
            bdf.columns = [c.strip().lower().replace(' ', '_') for c in bdf.columns]
            slot_list = list(TIMINGS.values())
            if st.button(f"Import {len(bdf)} Blocks", key="btn_imp_block"):
                count = 0
                for _, row in bdf.iterrows():
                    fac_v  = str(row.get('faculty', '')).strip()
                    day_v  = str(row.get('day', '')).strip()
                    slot_v = str(row.get('slot', '')).strip()
                    if fac_v and day_v in DAYS and slot_v in slot_list:
                        d_idx = DAYS.index(day_v)
                        s_idx = list(TIMINGS.keys())[slot_list.index(slot_v)]
                        st.session_state.unavailable_slots.append(
                            {'fac': fac_v, 'day': d_idx, 'slot': s_idx, 'desc': f"{day_v} {slot_v}"}
                        )
                        count += 1
                st.success(f"Imported {count} blocks!")
                st.rerun()
        except Exception as e:
            st.error(f"Error: {e}")

    if st.session_state.faculty:
        with st.expander("Add Block Manually"):
            b_fac  = st.selectbox("Faculty", st.session_state.faculty, key="block_fac")
            b_day  = st.selectbox("Day", DAYS, key="block_day")
            b_time = st.selectbox("Slot", list(TIMINGS.values()), key="block_time")
            if st.button("Block Slot", key="btn_block"):
                d_idx = DAYS.index(b_day)
                s_idx = list(TIMINGS.keys())[list(TIMINGS.values()).index(b_time)]
                st.session_state.unavailable_slots.append(
                    {'fac': b_fac, 'day': d_idx, 'slot': s_idx, 'desc': f"{b_day} {b_time}"}
                )
                st.rerun()

    if st.session_state.unavailable_slots:
        st.write("**Active Blocks:**")
        for i, u in enumerate(st.session_state.unavailable_slots):
            c1, c2 = st.columns([3, 1])
            c1.text(f"{u['fac']}: {u['desc']}")
            if c2.button("X", key=f"del_blk_{i}"):
                st.session_state.unavailable_slots.pop(i)
                st.rerun()


# ==========================================
# MAIN AREA
# ==========================================
st.title("🎓 Atria MCA Scheduler")

# Legend
leg = st.columns(4)
leg[0].markdown("<span style='background:#ddeeff;padding:4px 10px;border-radius:4px'>📚 Academic</span>", unsafe_allow_html=True)
leg[1].markdown("<span style='background:#d5f5e3;padding:4px 10px;border-radius:4px'>🔬 Lab</span>", unsafe_allow_html=True)
leg[2].markdown("<span style='background:#fff9c4;padding:4px 10px;border-radius:4px'>★ Elective</span>", unsafe_allow_html=True)
leg[3].markdown("<span style='background:#fdecea;padding:4px 10px;border-radius:4px'>🛑 Activity</span>", unsafe_allow_html=True)

st.divider()

# Solver settings
with st.expander("⚙️ Solver Settings"):
    solver_timeout = st.slider(
        "Solver Timeout (seconds)", min_value=10, max_value=120, value=30, step=5,
        help="Increase for complex schedules with many sections/subjects."
    )

# Generate button
if st.button("🚀 Generate Schedule", type="primary", use_container_width=True):
    errors = []
    if not st.session_state.sections:
        errors.append("No sections defined.")
    if not st.session_state.faculty:
        errors.append("No faculty added.")
    if not any([st.session_state.subjects, st.session_state.lab_groups, st.session_state.electives]):
        errors.append("No subjects, labs, or electives added.")

    if errors:
        for err in errors:
            st.error(f"❌ {err}")
    else:
        with st.spinner("Solving constraints — this may take a moment..."):
            results, workload = generate_schedule(
                st.session_state.sections,
                st.session_state.faculty,
                st.session_state.subjects,
                st.session_state.lab_groups,
                st.session_state.electives,
                st.session_state.activities,
                st.session_state.unavailable_slots,
                solver_timeout=solver_timeout,
            )

        if results:
            st.session_state.last_results  = {k: v.to_dict() for k, v in results.items()}
            st.session_state.last_workload = workload
            st.success("✅ Schedule generated successfully!")
        else:
            st.error("❌ **No feasible schedule found.**")
            st.warning(
                "**Possible fixes:**\n"
                "- Reduce sessions per subject or lab\n"
                "- Add more faculty members\n"
                "- Remove or reduce blocked faculty slots\n"
                "- Reduce the number of sections\n"
                "- Increase the solver timeout above"
            )

# Display results
if st.session_state.last_results:
    results  = {k: pd.DataFrame(v) for k, v in st.session_state.last_results.items()}
    workload = st.session_state.last_workload

    tab_names = list(results.keys()) + ["📊 Workload", "👤 Faculty View"]
    all_tabs  = st.tabs(tab_names)

    for idx, sec in enumerate(results.keys()):
        with all_tabs[idx]:
            st.subheader(f"Timetable: {sec}")
            df = results[sec]
            st.dataframe(style_timetable(df), use_container_width=True, height=400)
            st.download_button(
                f"📄 Download {sec} CSV",
                df.to_csv().encode('utf-8'),
                f"{sec}_schedule.csv",
                "text/csv",
                key=f"dl_csv_{sec}"
            )

    # Single Excel download for all sections
    excel_bytes = export_timetable_excel(results)
    st.download_button(
        "📊 Download All Sections — Excel (color-coded)",
        excel_bytes,
        "full_timetable.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="dl_excel_all"
    )

    with all_tabs[-2]:
        show_workload(workload, st.session_state.faculty)

    with all_tabs[-1]:
        show_faculty_view(results, st.session_state.faculty)
