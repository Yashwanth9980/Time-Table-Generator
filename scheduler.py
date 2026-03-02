from ortools.sat.python import cp_model
import pandas as pd

TIMINGS = {
    0: '09:00 AM - 10:00 AM',
    1: '10:00 AM - 11:00 AM',
    2: '11:15 AM - 12:15 PM',
    3: '12:15 PM - 01:15 PM',
    # LUNCH BREAK
    4: '02:00 PM - 03:00 PM',
    5: '03:00 PM - 04:00 PM'
}
DAYS = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat']
SLOT_KEYS = list(TIMINGS.keys())
MORNING_SLOTS = [0, 1, 2, 3]
AFTERNOON_SLOTS = [4, 5]


def generate_schedule(sections, faculty, subjects, lab_groups, electives, activities, unavailable_slots, solver_timeout=30):
    model = cp_model.CpModel()
    solver = cp_model.CpSolver()

    solver.parameters.max_time_in_seconds = float(solver_timeout)
    solver.parameters.num_search_workers = 8

    # 1. FLATTEN ITEMS
    all_items = []
    for s in subjects:
        all_items.append({**s, 'type': 'academic', 'data': s, 'dur': 1})
    for lg in lab_groups:
        all_items.append({**lg, 'type': 'lab_group', 'data': lg, 'dur': lg['dur'], 'name': lg['group_name']})
    for e in electives:
        all_items.append({**e, 'type': 'elective', 'data': e, 'dur': 1, 'name': e['group_name']})
    for a in activities:
        all_items.append({**a, 'type': 'activity', 'data': a, 'dur': a['dur']})

    grid = {}
    # Fixed: use (var, weight) tuples instead of repeating vars N times
    penalty_terms = []

    fac_items_tracker = {f: [] for f in faculty}
    subject_first_hour_vars = {}
    faculty_first_hour_vars = {f: [] for f in faculty}
    section_slot_vars = {sec: {d: {s: [] for s in SLOT_KEYS} for d in range(len(DAYS))} for sec in sections}

    # 2. MERGE LOGIC
    merged_map = {}
    items_by_key = {}
    for idx, item in enumerate(all_items):
        if item['type'] in ['elective', 'lab_group']:
            key = (item['type'], item['name'])
            if key not in items_by_key:
                items_by_key[key] = []
            items_by_key[key].append(idx)

    for key, indices in items_by_key.items():
        if len(indices) > 1:
            base_idx = indices[0]
            base_item = all_items[base_idx]
            if base_item['type'] == 'lab_group' and not base_item['data'].get('is_parallel', False):
                continue

            def get_fac_sig(itm):
                if itm['type'] == 'elective':
                    return frozenset(s['fac'] for s in itm['data']['subs'])
                elif itm['type'] == 'lab_group':
                    return tuple(itm['data'].get(f'fac_b{i}') for i in range(1, 10) if itm['data'].get(f'fac_b{i}'))
                return None

            base_sig = get_fac_sig(base_item)
            for other_idx in indices[1:]:
                other_item = all_items[other_idx]
                if base_item['type'] == 'lab_group' and not other_item['data'].get('is_parallel', False):
                    continue
                if base_sig == get_fac_sig(other_item):
                    merged_map[other_idx] = base_idx
                    merged_map[base_idx] = base_idx

    # 3. VARIABLES & COST FUNCTION
    for idx, item in enumerate(all_items):
        sec_sub_key = (item['section'], item['name'])
        if sec_sub_key not in subject_first_hour_vars:
            subject_first_hour_vars[sec_sub_key] = []

        involved_facs = []
        if item['type'] in ['academic', 'activity']:
            if item['data']['fac'] in faculty:
                involved_facs.append(item['data']['fac'])
        elif item['type'] == 'elective':
            for sub in item['data']['subs']:
                if sub['fac'] in faculty:
                    involved_facs.append(sub['fac'])
        elif item['type'] == 'lab_group':
            for i in range(1, 10):
                f_name = item['data'].get(f'fac_b{i}')
                if f_name and f_name in faculty:
                    involved_facs.append(f_name)

        for d in range(len(DAYS)):
            max_start = len(SLOT_KEYS) - item['dur']
            for s in range(max_start + 1):
                var = model.NewBoolVar(f"item_{idx}_{d}_{s}")
                grid[(idx, d, s)] = var
                end_s = s + item['dur'] - 1

                # --- LUNCH PROTECTION ---
                is_safe_morning = (s <= 3) and (end_s <= 3)
                is_safe_afternoon = (s >= 4) and (end_s >= 4)
                if not (is_safe_morning or is_safe_afternoon):
                    model.Add(var == 0)

                # --- ACTIVITY: No Morning Mon-Fri ---
                if item['type'] == 'activity' and d != 5:
                    touches_morning = any((s + offset) in MORNING_SLOTS for offset in range(item['dur']))
                    if touches_morning:
                        model.Add(var == 0)

                # --- TRACKING ---
                for f in involved_facs:
                    fac_items_tracker[f].append({
                        'day': d, 'start': s, 'end': end_s,
                        'dur': item['dur'], 'type': item['type'],
                        'var': var, 'idx': idx
                    })
                    if s == 0:
                        faculty_first_hour_vars[f].append(var)

                for dur_offset in range(item['dur']):
                    curr_s = s + dur_offset
                    if curr_s in section_slot_vars[item['section']][d]:
                        section_slot_vars[item['section']][d][curr_s].append(var)

                # --- COST (weighted, memory-efficient) ---
                if d == 5:
                    penalty_terms.append((var, 10000))
                gravity_cost = s * 10 + (50 if s >= 4 else 0)
                if gravity_cost > 0:
                    penalty_terms.append((var, gravity_cost))

                if s == 0:
                    subject_first_hour_vars[sec_sub_key].append(var)

    # 4. CONSTRAINTS

    # A. Sync Merged
    for follower_idx, leader_idx in merged_map.items():
        if follower_idx != leader_idx:
            for d in range(len(DAYS)):
                for s in range(len(SLOT_KEYS)):
                    if (follower_idx, d, s) in grid and (leader_idx, d, s) in grid:
                        model.Add(grid[(follower_idx, d, s)] == grid[(leader_idx, d, s)])

    # B. Section Integrity
    for sec in sections:
        sec_indices = [i for i, x in enumerate(all_items) if x['section'] == sec]
        for d in range(len(DAYS)):
            for s in range(len(SLOT_KEYS)):
                active_vars = []
                for idx in sec_indices:
                    item = all_items[idx]
                    for dur_offset in range(item['dur']):
                        start_slot = s - dur_offset
                        if start_slot >= 0 and (idx, d, start_slot) in grid:
                            active_vars.append(grid[(idx, d, start_slot)])
                model.Add(sum(active_vars) <= 1)

    # C. Faculty Integrity
    all_faculty = set(faculty)
    for d in range(len(DAYS)):
        for s in range(len(SLOT_KEYS)):
            fac_usage = {f: [] for f in all_faculty}
            for idx, item in enumerate(all_items):
                if idx in merged_map and merged_map[idx] != idx:
                    continue
                for dur_offset in range(item['dur']):
                    start_slot = s - dur_offset
                    if start_slot >= 0 and (idx, d, start_slot) in grid:
                        involved = []
                        if item['type'] in ['academic', 'activity']:
                            if item['data']['fac'] in faculty:
                                involved.append(item['data']['fac'])
                        elif item['type'] == 'elective':
                            for sub in item['data']['subs']:
                                if sub['fac'] in faculty:
                                    involved.append(sub['fac'])
                        elif item['type'] == 'lab_group':
                            for i in range(1, 10):
                                f_name = item['data'].get(f'fac_b{i}')
                                if f_name and f_name in faculty:
                                    involved.append(f_name)
                        for f in involved:
                            if f in fac_usage:
                                fac_usage[f].append(grid[(idx, d, start_slot)])
            for f in all_faculty:
                model.Add(sum(fac_usage[f]) <= 1)

    # D. Frequency
    for idx, item in enumerate(all_items):
        model.Add(
            sum(grid[(idx, d, s)] for d in range(len(DAYS)) for s in range(len(SLOT_KEYS)) if (idx, d, s) in grid)
            == item['sessions']
        )

    # E. 1st Hour Diversity
    for key, vars_list in subject_first_hour_vars.items():
        if vars_list:
            model.Add(sum(vars_list) <= 2)
    for f in all_faculty:
        if faculty_first_hour_vars[f]:
            model.Add(sum(faculty_first_hour_vars[f]) <= 2)

    # F. Blocked Slots
    for block in unavailable_slots:
        b_fac = block['fac'].strip()
        b_day, b_slot = block['day'], block['slot']
        for idx, item in enumerate(all_items):
            involved_list = []
            if item['type'] in ['academic', 'activity']:
                involved_list.append(item['data']['fac'])
            elif item['type'] == 'elective':
                for sub in item['data']['subs']:
                    involved_list.append(sub['fac'])
            elif item['type'] == 'lab_group':
                for i in range(1, 10):
                    f = item['data'].get(f'fac_b{i}')
                    if f:
                        involved_list.append(f)
            is_involved = any(f and f.strip() == b_fac for f in involved_list)
            if is_involved:
                for s in range(len(SLOT_KEYS) - item['dur'] + 1):
                    if s <= b_slot < s + item['dur']:
                        if (idx, b_day, s) in grid:
                            model.Add(grid[(idx, b_day, s)] == 0)

    # G. Max Daily Classes (4 academic per faculty)
    for f in all_faculty:
        f_items = fac_items_tracker[f]
        for d in range(len(DAYS)):
            academic_vars = [x['var'] for x in f_items if x['day'] == d and x['type'] != 'activity']
            if academic_vars:
                model.Add(sum(academic_vars) <= 4)

    # H. No Student Gaps (Soft Constraint)
    for sec in sections:
        for d in range(len(DAYS)):
            for s in range(len(SLOT_KEYS) - 1):
                if s == 3:
                    continue
                vars_current = section_slot_vars[sec][d][s]
                vars_next = section_slot_vars[sec][d][s + 1]
                if vars_current and vars_next:
                    is_curr = model.NewBoolVar(f'occ_{sec}_{d}_{s}')
                    is_next = model.NewBoolVar(f'occ_{sec}_{d}_{s+1}')
                    model.Add(sum(vars_current) >= 1).OnlyEnforceIf(is_curr)
                    model.Add(sum(vars_current) == 0).OnlyEnforceIf(is_curr.Not())
                    model.Add(sum(vars_next) >= 1).OnlyEnforceIf(is_next)
                    model.Add(sum(vars_next) == 0).OnlyEnforceIf(is_next.Not())
                    is_gap = model.NewBoolVar(f'gap_{sec}_{d}_{s}')
                    model.AddBoolAnd([is_curr.Not(), is_next]).OnlyEnforceIf(is_gap)
                    penalty_terms.append((is_gap, 5000))

    # I. No Continuous Classes for Faculty (Hard)
    for f in all_faculty:
        f_items = fac_items_tracker[f]
        for d in range(len(DAYS)):
            day_items = [x for x in f_items if x['day'] == d]
            for i1 in range(len(day_items)):
                for i2 in range(len(day_items)):
                    if i1 == i2:
                        continue
                    a, b = day_items[i1], day_items[i2]
                    if a['end'] + 1 == b['start']:
                        model.Add(a['var'] + b['var'] <= 1)

    # SOLVE with weighted objective (memory-efficient fix)
    if penalty_terms:
        p_vars = [v for v, _ in penalty_terms]
        p_weights = [w for _, w in penalty_terms]
        model.Minimize(cp_model.LinearExpr.WeightedSum(p_vars, p_weights))

    status = solver.Solve(model)

    if status not in [cp_model.OPTIMAL, cp_model.FEASIBLE]:
        return None, None

    # BUILD RESULTS
    results = {}
    workload = {f: {d: 0 for d in DAYS} for f in faculty}

    for sec in sections:
        display_grid = [['' for _ in SLOT_KEYS] for _ in DAYS]
        sec_indices = [i for i, x in enumerate(all_items) if x['section'] == sec]

        for idx in sec_indices:
            item = all_items[idx]
            for d in range(len(DAYS)):
                for s in range(len(SLOT_KEYS)):
                    if (idx, d, s) not in grid or not solver.Value(grid[(idx, d, s)]):
                        continue

                    if item['type'] == 'elective':
                        subs_str = "/".join(sub['name'] for sub in item['data']['subs'])
                        merge_tag = " [Global]" if idx in merged_map else ""
                        label = f"★ {item['name']}{merge_tag}\n[{subs_str}]"
                        for sub in item['data']['subs']:
                            if sub['fac'] in workload:
                                workload[sub['fac']][DAYS[d]] += 1

                    elif item['type'] == 'lab_group':
                        batch_parts = []
                        for i in range(1, 10):
                            f = item['data'].get(f'fac_b{i}')
                            if f:
                                batch_parts.append(f"B{i}:{f}")
                                if f in workload:
                                    workload[f][DAYS[d]] += item['dur']
                        merge_tag = " [Parallel]" if idx in merged_map else ""
                        label = f"🔬 {item['name']}{merge_tag}\n({', '.join(batch_parts)})"

                    elif item['type'] == 'activity':
                        label = f"🛑 {item['name']}"

                    else:
                        label = f"{item['name']}\n({item['data']['fac']})"
                        if item['data']['fac'] in workload:
                            workload[item['data']['fac']][DAYS[d]] += 1

                    for dur in range(item['dur']):
                        if s + dur < len(SLOT_KEYS):
                            display_grid[d][s + dur] = label

        results[sec] = pd.DataFrame(
            display_grid,
            index=DAYS,
            columns=[TIMINGS[i] for i in sorted(TIMINGS.keys())]
        )

    return results, workload
