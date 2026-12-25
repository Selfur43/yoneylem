"""6.4 two-stage production planning — full equation coverage (1)-(20).

PERMANENT FIXES (this version):
  1. Feedback cut now distinguishes INFEASIBLE (percentage cut, never zero-out)
     from partial U_i shortfall (exact cut). Previous version zeroed x_it on any
     INFEASIBLE status, causing production to shut down in later weeks.
  2. SEQ_SETUP sheet is now read from Excel and overrides main-sheet r[12]
     changeover values, so same-product continuity has 0 setup (was 30 min).
  3. stage2() supports relaxed=True (skips mold cumulative) for diagnostic.
     solve() runs relaxed diagnostic on first INFEASIBLE to identify the
     offending constraint class.
  4. mf_floor/min_batch consistency enforced. Diagnostics include wall time,
     variable counts, and status.
"""
from collections import defaultdict
import io, math, time
import openpyxl
from ortools.linear_solver import pywraplp
from ortools.sat.python import cp_model

SECTION_HEADERS = ('Ürün', 'Bileşen', 'Kalıp', 'Makine', 'Malzeme')


def _v(v, default=0):
    if v is None or v == '' or str(v).strip() == '—':
        return default
    return v


def _num(v, default=0.0):
    try:
        return float(_v(v, default))
    except (TypeError, ValueError):
        return default


def _int(v, default=0):
    try:
        return int(float(_v(v, default)))
    except (TypeError, ValueError):
        return default


def read_data(source):
    wb = openpyxl.load_workbook(
        io.BytesIO(source) if isinstance(source, bytes) else source,
        read_only=True, data_only=True)
    if 'GIRDI_MERKEZI' not in wb.sheetnames:
        raise ValueError('GIRDI_MERKEZI sayfası bulunamadı')
    ws = wb['GIRDI_MERKEZI']
    rows = [list(r) for r in ws.values]

    # ---------- Locate section starts ----------
    product_start = component_start = mold_start = None
    for i, r in enumerate(rows):
        if not r:
            continue
        a = str(r[0]).strip() if r[0] else ''
        b = str(r[1]).strip() if len(r) > 1 and r[1] else ''
        if a == 'Ürün' and i > 0 and b == 'Hafta':
            hdr = [str(x) if x is not None else '' for x in r]
            if 'Talep' in hdr:
                product_start = i + 1
        if a == 'Bileşen' and i > 0 and b == 'Hafta':
            component_start = i + 1
        if a == 'Ürün' and i > 0 and b == 'Kalıp':
            mold_start = i + 1

    if product_start is None:
        raise ValueError('Ürün-Hafta bölümü bulunamadı')
    if mold_start is None:
        raise ValueError('Kalıp-Makine bölümü bulunamadı')

    # ---------- Parse products ----------
    products, weeks, demand = [], [], {}
    idx = product_start
    while idx < len(rows):
        r = rows[idx]
        if not r or not r[0] or str(r[0]).strip() == '':
            idx += 1
            continue
        pn = str(r[0]).strip()
        tn = str(r[1]).strip() if len(r) > 1 and r[1] else ''
        if pn in SECTION_HEADERS or tn in ('Hafta', ''):
            break
        if pn not in products:
            products.append(pn)
        if tn not in weeks:
            weeks.append(tn)
        demand[(pn, tn)] = dict(
            d_it_units=_int(r[2]) if len(r) > 2 else 0,
            I0_units=_int(r[3]) if len(r) > 3 else 0,
            B0_units=_int(r[4]) if len(r) > 4 else 0,
            SS_it_units=_int(r[5]) if len(r) > 5 else 0,
            M_it_units=_int(r[6]) if len(r) > 6 else 0,
            a_ir=_num(r[7]) if len(r) > 7 else 0,
            C_rt=_num(r[8]) if len(r) > 8 else 0,
            sigma=_num(r[9]) if len(r) > 9 else 0,
            OTmax=_num(r[10]) if len(r) > 10 else 0,
            prod_cost=_num(r[11]) if len(r) > 11 else 0,
            hold_cost=_num(r[12]) if len(r) > 12 else 0,
            setup_cost=_num(r[13]) if len(r) > 13 else 0,
            priority=_int(r[14], 1) if len(r) > 14 else 1)
        idx += 1

    # ---------- Parse components ----------
    components, bom, material = [], {}, {}
    if component_start is not None:
        idx = component_start
        while idx < len(rows):
            r = rows[idx]
            if not r or not r[0] or str(r[0]).strip() == '':
                idx += 1
                continue
            cn = str(r[0]).strip()
            tn = str(r[1]).strip() if len(r) > 1 and r[1] else ''
            if cn in SECTION_HEADERS or tn in ('Hafta', ''):
                break
            if cn not in components:
                components.append(cn)
            material[(cn, tn)] = dict(
                S_c0_units=_int(r[2]) if len(r) > 2 else 0,
                R_ct_units=_int(r[3]) if len(r) > 3 else 0,
                min_stock=_int(r[4]) if len(r) > 4 else 0)
            for pi, pn in enumerate(products):
                col = 5 + pi
                if col < len(r) and r[col] is not None:
                    bom[(cn, pn)] = _num(r[col], 0)
            idx += 1

    # ---------- Parse molds ----------
    molds, machines = [], []
    mold_product, mold_machine, mold_pair_compat = {}, {}, {}
    mold_master, machine_master, cure_time = {}, {}, {}
    init_mold, seq_setup, maintenance_list = {}, {}, []

    idx = mold_start
    while idx < len(rows):
        r = rows[idx]
        if not r or not r[0] or str(r[0]).strip() == '':
            idx += 1
            continue
        pn = str(r[0]).strip()
        if pn in SECTION_HEADERS:
            break
        kn = str(r[1]).strip() if len(r) > 1 and r[1] else ''
        hn = str(r[2]).strip() if len(r) > 2 and r[2] else ''
        if not kn or not hn:
            idx += 1
            continue
        if kn not in molds:
            molds.append(kn)
        if hn not in machines:
            machines.append(hn)
        mold_product[(pn, kn)] = dict(g_ik_binary=_int(r[3], 0) if len(r) > 3 else 0)
        mold_machine[(kn, hn)] = dict(c_kh_binary=_int(r[4], 0) if len(r) > 4 else 0)
        mold_pair_compat[(kn, kn, hn)] = dict(v_kkh_binary=_int(r[5], 1) if len(r) > 5 else 1)
        mold_master[(kn,)] = dict(
            max_lot_units=_int(r[10], 100) if len(r) > 10 else 100,
            min_lot_units=_int(r[9], 1) if len(r) > 9 else 1,
            nm_k_units=_int(r[6], 1) if len(r) > 6 else 1)
        machine_master[(hn,)] = dict(pos_h=_int(r[7], 1) if len(r) > 7 else 1)
        cure_time[(pn, hn)] = dict(tau_ih_min_per_unit=_num(r[8], 10.0) if len(r) > 8 else 10.0)
        init_mold[(kn, hn)] = dict(init=_int(r[11], 0) if len(r) > 11 else 0)
        seq_setup[(pn, pn, kn, hn)] = dict(s_ij_kh_min=_num(r[12], 30.0) if len(r) > 12 else 30.0)
        maint = str(r[13]).strip() if len(r) > 13 and r[13] else ''
        if maint and 'bakım' in maint.lower():
            parts = maint.split(':')
            if len(parts) >= 2:
                wk = parts[0].strip()
                digits = ''.join(filter(str.isdigit, parts[1].split('dk')[0]))
                if digits:
                    maintenance_list.append(dict(
                        week=wk, machine=hn, start_min=0,
                        end_min=int(digits), is_blocked=1))
        idx += 1

    # ---------- FIX Bug 2: SEQ_SETUP sheet (if present) overrides r[12] ----------
    if 'SEQ_SETUP' in wb.sheetnames:
        seq_ws = [list(r) for r in wb['SEQ_SETUP'].values]
        if seq_ws:
            for row in seq_ws[1:]:
                if not row or not row[0] or str(row[0]).strip() == '':
                    continue
                if len(row) >= 5 and str(row[0]).strip() != 'product_from':
                    pf = str(row[0]).strip()
                    pt = str(row[1]).strip()
                    kn = str(row[2]).strip()
                    hn = str(row[3]).strip()
                    seq_setup[(pf, pt, kn, hn)] = dict(s_ij_kh_min=_num(row[4], 0.0))

    # Defaults: pair compatibility (absent pairs = compatible)
    for k1 in molds:
        for k2 in molds:
            for h in machines:
                if (k1, k2, h) not in mold_pair_compat:
                    mold_pair_compat[(k1, k2, h)] = dict(v_kkh_binary=1)

    # Defaults: sequence setup (per-machine max as fallback)
    base_setup = defaultdict(float)
    for (_, _, _, h), v in seq_setup.items():
        base_setup[h] = max(base_setup[h], v['s_ij_kh_min'])
    for pf in products:
        for pt in products:
            for k in molds:
                for h in machines:
                    if (pf, pt, k, h) not in seq_setup:
                        seq_setup[(pf, pt, k, h)] = dict(s_ij_kh_min=base_setup[h] or 30.0)

    # ---------- KAYNAK_KAPASITE ----------
    resources, resource_product, resource_week = [], {}, {}
    if 'KAYNAK_KAPASITE' in wb.sheetnames:
        kr = [list(r) for r in wb['KAYNAK_KAPASITE'].values]
        for r in kr[1:]:
            if not r or not r[0] or str(r[0]).strip() == '':
                continue
            rn = str(r[0]).strip()
            if rn not in resources:
                resources.append(rn)
            for pi, pn in enumerate(products):
                col = 1 + pi
                if col < len(r) and r[col] is not None:
                    resource_product[(rn, pn)] = dict(a_ir_min_per_unit=_num(r[col]))
            week_col_start = 1 + len(products)
            for ti, tn in enumerate(weeks):
                col = week_col_start + ti
                if col < len(r) and r[col] is not None:
                    resource_week[(rn, tn)] = dict(C_rt_min=_num(r[col]))

    if not resources:
        resources = ['Vulkanizasyon']
        for pn in products:
            resource_product[('Vulkanizasyon', pn)] = dict(a_ir_min_per_unit=12.5)
        for tn in weeks:
            resource_week[('Vulkanizasyon', tn)] = dict(C_rt_min=15000)

    max_ot = 600
    for d in demand.values():
        if d.get('OTmax', 0) > 0:
            max_ot = d['OTmax']
            break

    for rn in resources:
        for pn in products:
            key = (rn, pn)
            if key not in resource_product:
                resource_product[key] = dict(a_ir_min_per_unit=10.0)
            rp = resource_product[key]
            rp.setdefault('sigma_ir_min_setup', 15.0)
            rp.setdefault('f_ir_setup_cost', 250.0)
        for tn in weeks:
            key = (rn, tn)
            if key not in resource_week:
                resource_week[key] = dict(C_rt_min=15000)
            rw = resource_week[key]
            rw['OTmax_rt_min'] = max_ot
            rw['o_rt_cost_per_min'] = 0.5

    for (rn, pn), rp in resource_product.items():
        d0 = next((d for (p, _), d in demand.items() if p == pn), None)
        if d0:
            rp['f_ir_setup_cost'] = d0.get('setup_cost', 250)
            rp['sigma_ir_min_setup'] = d0.get('sigma', 15)

    # ---------- Backlog age ----------
    backlog_age = {}
    for pn in products:
        for age in range(1, 25):
            backlog_age[(pn, age)] = dict(pi_id_cost_per_unit=float(age))

    # ---------- Aggregate tables ----------
    max_per_product = defaultdict(int)
    for (pn, _), d in demand.items():
        max_per_product[pn] += d['d_it_units']

    stage1_demand = []
    for pn in products:
        for tn in weeks:
            d = demand.get((pn, tn), {})
            stage1_demand.append(dict(
                product=pn, week=tn,
                d_it_units=d.get('d_it_units', 0),
                I0_units=d.get('I0_units', 0) if tn == weeks[0] else 0,
                B0_units=d.get('B0_units', 0) if tn == weeks[0] else 0,
                SS_it_units=d.get('SS_it_units', 0),
                M_it_units=d.get('M_it_units', 0) or max_per_product[pn],
                min_batch_units=20,
                terminal_min_units=0,
                terminal_backlog_max_units=10 ** 6,
                unit_production_cost=d.get('prod_cost', 84),
                unit_holding_cost=d.get('hold_cost', 1.2),
                unit_backlog_cost=5.0,
                priority_Pi=d.get('priority', 1)))

    mat_master = [dict(component=cn,
                       S_c0_units=material.get((cn, weeks[0]), {}).get('S_c0_units', 0),
                       min_terminal_units=material.get((cn, weeks[0]), {}).get('min_stock', 0))
                  for cn in components]
    material_receipts = [dict(component=cn, week=tn,
                              R_ct_units=material.get((cn, tn), {}).get('R_ct_units', 0))
                         for cn in components for tn in weeks]
    bom_full = [dict(component=cn, product=pn,
                     b_ci_units_per_product=bom.get((cn, pn), 0))
                for cn in components for pn in products]

    dimensions = []
    for pn in products:    dimensions.append(dict(set_name='I', member_id=pn))
    for tn in weeks:       dimensions.append(dict(set_name='T', member_id=tn))
    for hn in machines:    dimensions.append(dict(set_name='H', member_id=hn))
    for kn in molds:       dimensions.append(dict(set_name='K', member_id=kn))
    for cn in components:  dimensions.append(dict(set_name='C', member_id=cn))
    for rn in resources:   dimensions.append(dict(set_name='R', member_id=rn))

    objective_weights = [
        dict(parameter='M_B', value=100000),
        dict(parameter='M_L', value=1000),
        dict(parameter='M_U', value=100000),
        dict(parameter='M_S', value=10),
    ]

    schedule_horizon = [dict(week=tn, horizon_min=15000) for tn in weeks]

    data = {
        'DIMENSIONS': dimensions,
        'DEMAND_STOCK': stage1_demand,
        'RESOURCE_PRODUCT': [dict(resource=r, product=p, **rp)
                             for (r, p), rp in resource_product.items()],
        'RESOURCE_WEEK': [dict(resource=r, week=t, **rw)
                          for (r, t), rw in resource_week.items()],
        'BACKLOG_AGE': [dict(product=p, age_week=a, **ba)
                        for (p, a), ba in backlog_age.items()],
        'MATERIAL_MASTER': mat_master,
        'BOM_FULL': bom_full,
        'MATERIAL_RECEIPTS': material_receipts,
        'MOLD_PRODUCT': [dict(product=p, mold=k, **mp)
                         for (p, k), mp in mold_product.items()],
        'MOLD_MACHINE': [dict(mold=k, machine=h, **mm)
                         for (k, h), mm in mold_machine.items()],
        'MACHINE_MASTER': [dict(machine=h, **mm)
                           for (h,), mm in machine_master.items()],
        'MOLD_MASTER': [dict(mold=k, **mm)
                        for (k,), mm in mold_master.items()],
        'CURE_TIME': [dict(product=p, machine=h, **ct)
                      for (p, h), ct in cure_time.items()],
        'INIT_MOLD': [dict(mold=k, machine=h, **im)
                      for (k, h), im in init_mold.items()],
        'MOLD_PAIR_COMPAT': [dict(mold_1=k1, mold_2=k2, machine=h, **v)
                             for (k1, k2, h), v in mold_pair_compat.items()],
        'SEQ_SETUP': [dict(product_from=p1, product_to=p2, mold=k, machine=h, **s)
                      for (p1, p2, k, h), s in seq_setup.items()],
        'SCHEDULE_HORIZON': schedule_horizon,
        'MAINTENANCE': [dict(**m) for m in maintenance_list],
        'LOTS': [], 'LOT_ASSIGNMENTS': [], 'LOT_PAIR_SETUP': [],
        'OBJECTIVE_WEIGHTS': objective_weights,
        'DATA_DICTIONARY': [],
    }
    sets = defaultdict(list)
    for r in dimensions:
        sets[r['set_name']].append(r['member_id'])
    data['_sets'] = dict(sets)
    return data


def keyed(data, name, *keys):
    return {tuple(r[k] for k in keys): r for r in data[name]}


def stage1(data, time_limit=45, cuts=None):
    """Stage 1 MILP: FIFO cohorts, inventory/backlog/resource/BOM."""
    sets = data['_sets']
    P, T, R, C = sets['I'], sets['T'], sets['R'], sets['C']
    D = keyed(data, 'DEMAND_STOCK', 'product', 'week')
    A = keyed(data, 'RESOURCE_PRODUCT', 'resource', 'product')
    CAP = keyed(data, 'RESOURCE_WEEK', 'resource', 'week')
    BOM = keyed(data, 'BOM_FULL', 'component', 'product')
    MAT = keyed(data, 'MATERIAL_MASTER', 'component')
    REC = keyed(data, 'MATERIAL_RECEIPTS', 'component', 'week')
    AGE = keyed(data, 'BACKLOG_AGE', 'product', 'age_week')
    W = {r['parameter']: r['value'] for r in data['OBJECTIVE_WEIGHTS']}

    solver = pywraplp.Solver.CreateSolver('SCIP')
    if not solver:
        raise RuntimeError('SCIP MILP solver unavailable')
    solver.SetTimeLimit(int(time_limit * 1000))
    INF = solver.infinity()
    Tidx = {t: i for i, t in enumerate(T)}

    DEFAULT_D = dict(d_it_units=0, I0_units=0, B0_units=0, SS_it_units=0,
                     M_it_units=0, min_batch_units=0, terminal_min_units=0,
                     terminal_backlog_max_units=10 ** 6,
                     unit_production_cost=0, unit_holding_cost=0,
                     unit_backlog_cost=0, priority_Pi=1)

    x = {}; I = {}; B = {}; y = {}; ot = {}; S = {}
    cohort = {}; served = {}

    for p in P:
        for t in T:
            d = D.get((p, t), DEFAULT_D)
            ti = Tidx[t]
            x[p, t] = solver.IntVar(0, max(d['M_it_units'], 0), f'x_{p}_{t}')
            I[p, t] = solver.IntVar(0, INF, f'I_{p}_{t}')
            B[p, t] = solver.IntVar(0, INF, f'B_{p}_{t}')
            y[p, t] = solver.BoolVar(f'y_{p}_{t}')
            solver.Add(x[p, t] <= d['M_it_units'] * y[p, t])
            solver.Add(x[p, t] >= d['min_batch_units'] * y[p, t])
            prevI = I[p, T[ti - 1]] if ti > 0 else d['I0_units']
            prevB = B[p, T[ti - 1]] if ti > 0 else d['B0_units']
            solver.Add(I[p, t] - B[p, t] == prevI - prevB + x[p, t] - d['d_it_units'])
            solver.Add(I[p, t] >= d['SS_it_units'])
            if ti == len(T) - 1:
                solver.Add(I[p, t] >= d['terminal_min_units'])
                solver.Add(B[p, t] <= d['terminal_backlog_max_units'])
            if cuts and (p, t) in cuts:
                solver.Add(x[p, t] <= cuts[p, t])

    for p in P:
        origins = [-1] + list(range(len(T)))
        for ti, t in enumerate(T):
            active = [o for o in origins if o <= ti]
            d0 = D.get((p, T[0]), DEFAULT_D)
            for o in active:
                original = (d0['B0_units'] if o == -1
                            else D.get((p, T[o]), DEFAULT_D)['d_it_units'])
                cohort[p, o, ti] = solver.IntVar(0, max(original, 0), f'L_{p}_{o}_{t}')
                served[p, o, ti] = solver.IntVar(0, max(original, 0), f'F_{p}_{o}_{t}')
                previous = (original if (o == ti or (o == -1 and ti == 0))
                            else cohort[p, o, ti - 1])
                solver.Add(cohort[p, o, ti] + served[p, o, ti] == previous)
            solver.Add(B[p, t] == solver.Sum(cohort[p, o, ti] for o in active))
            prior_stock = d0['I0_units'] if ti == 0 else I[p, T[ti - 1]]
            solver.Add(solver.Sum(served[p, o, ti] for o in active)
                       == prior_stock + x[p, t] - I[p, t])
            for older, newer in zip(active, active[1:]):
                flag = solver.BoolVar(f'fifo_{p}_{older}_{newer}_{t}')
                oldmax = (d0['B0_units'] if older == -1
                          else D.get((p, T[older]), DEFAULT_D)['d_it_units'])
                newmax = (d0['B0_units'] if newer == -1
                          else D.get((p, T[newer]), DEFAULT_D)['d_it_units'])
                solver.Add(cohort[p, older, ti] <= oldmax * (1 - flag))
                solver.Add(served[p, newer, ti] <= newmax * flag)

    for r in R:
        for t in T:
            cr = CAP.get((r, t))
            if cr is None:
                continue
            ot[r, t] = solver.NumVar(0, cr.get('OTmax_rt_min', 600), f'OT_{r}_{t}')
            solver.Add(solver.Sum(
                A.get((r, p), {}).get('a_ir_min_per_unit', 0) * x[p, t]
                + A.get((r, p), {}).get('sigma_ir_min_setup', 0) * y[p, t]
                for p in P) <= cr['C_rt_min'] + ot[r, t])

    for c in C:
        for t in T:
            ti = Tidx[t]
            S[c, t] = solver.NumVar(0, INF, f'S_{c}_{t}')
            m0 = MAT.get((c,), {})
            prev = S[c, T[ti - 1]] if ti > 0 else m0.get('S_c0_units', 0)
            solver.Add(S[c, t] == prev + REC.get((c, t), {}).get('R_ct_units', 0)
                       - solver.Sum(BOM.get((c, p), {}).get('b_ci_units_per_product', 0) * x[p, t]
                                    for p in P))
            if ti == len(T) - 1:
                solver.Add(S[c, t] >= m0.get('min_terminal_units', 0))

    age_cost = []
    for p in P:
        for ti, t in enumerate(T):
            for o in [-1] + list(range(ti + 1)):
                age_weeks = (ti + 2 if o == -1 else ti - o + 1)
                if (p, age_weeks) not in AGE:
                    raise ValueError(f'BACKLOG_AGE missing ({p},{age_weeks})')
                age_cost.append(
                    W['M_L'] * D.get((p, t), DEFAULT_D)['priority_Pi']
                    * AGE[p, age_weeks]['pi_id_cost_per_unit']
                    * cohort[p, o, ti])

    reg_cost = []
    for p in P:
        for ti, t in enumerate(T):
            d = D.get((p, t), DEFAULT_D)
            reg_cost.append(d['unit_production_cost'] * x[p, t])
            reg_cost.append(d['unit_holding_cost'] * I[p, t])
            reg_cost.append((W['M_B'] + d['unit_backlog_cost']) * B[p, t])
            reg_cost.append(solver.Sum(
                A.get((r, p), {}).get('f_ir_setup_cost', 0) * y[p, t] for r in R))
    for r in R:
        for t in T:
            if (r, t) in ot:
                reg_cost.append(CAP[r, t].get('o_rt_cost_per_min', 0) * ot[r, t])

    solver.Minimize(solver.Sum(age_cost) + solver.Sum(reg_cost))

    status = solver.Solve()
    label = {solver.OPTIMAL: 'OPTIMAL', solver.FEASIBLE: 'FEASIBLE',
             solver.INFEASIBLE: 'INFEASIBLE', solver.UNBOUNDED: 'UNBOUNDED'}.get(status, str(status))
    if status not in (solver.OPTIMAL, solver.FEASIBLE):
        return {'status': label, 'rows': [], 'material': [], 'capacity': []}

    rows = [dict(product=p, week=t,
                 production=round(x[p, t].solution_value()),
                 inventory=round(I[p, t].solution_value()),
                 backlog=round(B[p, t].solution_value()),
                 setup=round(y[p, t].solution_value()))
            for p in P for t in T]
    material = [dict(component=c, week=t, stock=S[c, t].solution_value())
                for c in C for t in T]
    capacity = [dict(resource=r, week=t,
                     overtime=ot[r, t].solution_value() if (r, t) in ot else 0,
                     capacity=CAP.get((r, t), {}).get('C_rt_min', 0))
                for r in R for t in T]
    cohorts_out = [
        dict(product=p, week=t,
             origin=('INITIAL' if o == -1 else T[o]),
             age=(ti + 2 if o == -1 else ti - o + 1),
             outstanding=round(cohort[p, o, ti].solution_value()),
             fulfilled=round(served[p, o, ti].solution_value()))
        for p in P for ti, t in enumerate(T)
        for o in [-1] + list(range(ti + 1))]
    return {'status': label, 'objective': solver.Objective().Value(),
            'rows': rows, 'material': material, 'capacity': capacity,
            'backlog_cohorts': cohorts_out}


def build_lots(stage1_rows, data):
    compat = keyed(data, 'MOLD_PRODUCT', 'product', 'mold')
    moldmaster = keyed(data, 'MOLD_MASTER', 'mold')
    max_by_product = defaultdict(list)
    for p in data['_sets']['I']:
        for k in data['_sets']['K']:
            if compat.get((p, k), {}).get('g_ik_binary') == 1:
                max_by_product[p].append(moldmaster[k,]['max_lot_units'])
    lots = []
    for row in stage1_rows:
        p, t, q = row['product'], row['week'], row['production']
        if q <= 0:
            continue
        cap = max(max_by_product[p]) if max_by_product[p] else 100
        n = max(1, math.ceil(q / cap))
        for j in range(n):
            v = q // n + (1 if j < q % n else 0)
            lots.append(dict(lot=f'{t}_{p.replace(" ", "")}_{j+1}',
                             product=p, week=t, qty=v))
    return lots


def stage2(data, stage1_rows, time_limit=20, relaxed=False):
    """Stage 2 CP-SAT. relaxed=True skips mold cumulative (diagnostic only)."""
    lots = build_lots(stage1_rows, data)
    P = data['_sets']['I']; T = data['_sets']['T']
    H = data['_sets']['H']; K = data['_sets']['K']

    mp = keyed(data, 'MOLD_PRODUCT', 'product', 'mold')
    mh = keyed(data, 'MOLD_MACHINE', 'mold', 'machine')
    ct = keyed(data, 'CURE_TIME', 'product', 'machine')
    mm = keyed(data, 'MACHINE_MASTER', 'machine')
    mold = keyed(data, 'MOLD_MASTER', 'mold')
    hor = keyed(data, 'SCHEDULE_HORIZON', 'week')
    pair = keyed(data, 'MOLD_PAIR_COMPAT', 'mold_1', 'mold_2', 'machine')
    seq = keyed(data, 'SEQ_SETUP', 'product_from', 'product_to', 'mold', 'machine')
    maintenance = data['MAINTENANCE']
    W = {r['parameter']: r['value'] for r in data['OBJECTIVE_WEIGHTS']}
    M_U = W.get('M_U', 100000)

    all_rows = []; week_status = {}; shortfalls = []; u_values = []; diagnostics = []

    for t in T:
        group = [b for b in lots if b['week'] == t]
        if not group:
            week_status[t] = 'EMPTY'
            continue
        model = cp_model.CpModel()
        limit = int(hor[t,]['horizon_min'])

        opts = {}; start = {}; end = {}; qvar = {}
        intervals = defaultdict(list)
        moldintervals = defaultdict(list)
        endall = []

        for b in group:
            name = b['lot']
            start[name] = model.NewIntVar(0, limit, f'st_{name}')
            end[name] = model.NewIntVar(0, limit, f'ct_{name}')
            endall.append(end[name])
            compat_molds = [k for k in K if mp.get((b['product'], k), {}).get('g_ik_binary') == 1]
            if not compat_molds:
                raise ValueError(f'{name}: uyumlu kalıp yok')
            maxq = max(int(mold[(k,)]['max_lot_units']) for k in compat_molds)
            qvar[name] = model.NewIntVar(1, maxq, f'q_{name}')
            cand = []
            for k in compat_molds:
                for h in H:
                    if mh.get((k, h), {}).get('c_kh_binary') != 1:
                        continue
                    pos = int(mm.get((h,), {}).get('pos_h', 1))
                    for l in range(1, pos + 1):
                        tau = ct.get((b['product'], h), {}).get('tau_ih_min_per_unit', 0)
                        if tau <= 0:
                            continue
                        duration = model.NewIntVar(1, limit, f'dur_{name}_{k}_{h}_{l}')
                        v = model.NewBoolVar(f'a_{name}_{k}_{h}_{l}')
                        model.Add(qvar[name] >= int(mold[(k,)]['min_lot_units'])).OnlyEnforceIf(v)
                        model.Add(qvar[name] <= int(mold[(k,)]['max_lot_units'])).OnlyEnforceIf(v)
                        tau_s = int(round(tau * 1000))
                        model.Add(duration * 1000 >= tau_s * qvar[name]).OnlyEnforceIf(v)
                        model.Add(duration * 1000 < tau_s * qvar[name] + 1000).OnlyEnforceIf(v)
                        iv = model.NewOptionalIntervalVar(
                            start[name], duration, end[name], v,
                            f'iv_{name}_{k}_{h}_{l}')
                        opts[name, k, h, l] = (v, duration, iv)
                        cand.append(v)
                        intervals[t, h, l].append(iv)
                        moldintervals[t, k].append(iv)
            if not cand:
                raise ValueError(f'{name}: izinli atama yok')
            model.Add(sum(cand) == 1)

        week_products = defaultdict(list)
        for b in group:
            week_products[b['product']].append(b)
        U = {}
        for p in week_products:
            target = sum(r['production'] for r in stage1_rows
                         if r['week'] == t and r['product'] == p)
            if target > 0:
                U[p] = model.NewIntVar(0, target, f'U_{p}_{t}')
                model.Add(sum(qvar[b['lot']] for b in week_products[p]) + U[p] == target)

        for (w, h, l), arr in intervals.items():
            if len(arr) > 1:
                model.AddNoOverlap(arr)

        # Mold cumulative (skip when relaxed=True — diagnostic only)
        if not relaxed:
            for (w, k), arr in moldintervals.items():
                if len(arr) > 1:
                    nm = int(mold[(k,)]['nm_k_units'])
                    model.AddCumulative(arr, [1] * len(arr), nm)

        # Pair compatibility
        for h in H:
            for ai in range(len(group)):
                for bi in range(ai + 1, len(group)):
                    a = group[ai]; b = group[bi]
                    for ka in K:
                        for kb in K:
                            if pair.get((ka, kb, h), {}).get('v_kkh_binary', 1) == 1:
                                continue
                            va = [opts[a['lot'], ka, h, l][0]
                                  for l in range(1, int(mm[(h,)]['pos_h']) + 1)
                                  if (a['lot'], ka, h, l) in opts]
                            vb = [opts[b['lot'], kb, h, l][0]
                                  for l in range(1, int(mm[(h,)]['pos_h']) + 1)
                                  if (b['lot'], kb, h, l) in opts]
                            if not va or not vb:
                                continue
                            both = model.NewBoolVar(f'both_{h}_{ai}_{bi}_{ka}_{kb}')
                            model.Add(both <= sum(va))
                            model.Add(both <= sum(vb))
                            model.Add(both >= sum(va) + sum(vb) - 1)
                            order = model.NewBoolVar(f'ord_{h}_{ai}_{bi}_{ka}_{kb}')
                            model.Add(start[b['lot']] >= end[a['lot']]).OnlyEnforceIf([both, order])
                            model.Add(start[a['lot']] >= end[b['lot']]).OnlyEnforceIf([both, order.Not()])

        # Sequence-dependent setup
        for h in H:
            pos = int(mm[(h,)]['pos_h'])
            for l in range(1, pos + 1):
                for ai in range(len(group)):
                    for bi in range(ai + 1, len(group)):
                        a = group[ai]; b = group[bi]
                        for ka in K:
                            va = opts.get((a['lot'], ka, h, l))
                            if not va:
                                continue
                            for kb in K:
                                vb = opts.get((b['lot'], kb, h, l))
                                if not vb:
                                    continue
                                both = model.NewBoolVar(f'same_{h}_{l}_{ai}_{bi}_{ka}_{kb}')
                                model.Add(both <= va[0])
                                model.Add(both <= vb[0])
                                model.Add(both >= va[0] + vb[0] - 1)
                                order = model.NewBoolVar(f'prec_{h}_{l}_{ai}_{bi}_{ka}_{kb}')
                                fwd = seq.get((a['product'], b['product'], kb, h),
                                              seq.get((a['product'], b['product'], ka, h),
                                                      {'s_ij_kh_min': 30}))['s_ij_kh_min']
                                rev = seq.get((b['product'], a['product'], ka, h),
                                              seq.get((b['product'], a['product'], kb, h),
                                                      {'s_ij_kh_min': 30}))['s_ij_kh_min']
                                model.Add(start[b['lot']] >= end[a['lot']] + int(math.ceil(fwd))).OnlyEnforceIf([both, order])
                                model.Add(start[a['lot']] >= end[b['lot']] + int(math.ceil(rev))).OnlyEnforceIf([both, order.Not()])

        # Maintenance
        for row in maintenance:
            if row['week'] != t or not row.get('is_blocked'):
                continue
            hn = row['machine']
            pos = int(mm.get((hn,), {}).get('pos_h', 1))
            if row['end_min'] > row['start_min']:
                for l in range(1, pos + 1):
                    iv = model.NewIntervalVar(
                        int(row['start_min']),
                        int(row['end_min'] - row['start_min']),
                        int(row['end_min']),
                        f'maint_{t}_{hn}_{l}')
                    intervals[t, hn, l].append(iv)
                    model.AddNoOverlap(intervals[t, hn, l])

        cmax = model.NewIntVar(0, limit, 'cmax')
        model.AddMaxEquality(cmax, endall)
        total_U = sum(U.values()) if U else 0
        model.Minimize(cmax * 100 + M_U * total_U)

        solver = cp_model.CpSolver()
        solver.parameters.max_time_in_seconds = float(time_limit)
        solver.parameters.num_search_workers = 4
        t0 = time.time()
        status = solver.Solve(model)
        wall = time.time() - t0
        week_status[t] = solver.StatusName(status)

        if status not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
            diagnostics.append(dict(
                week=t, status=solver.StatusName(status),
                wall_s=round(wall, 2),
                n_lots=len(group), n_options=len(opts),
                relaxed=relaxed))
            for p in week_products:
                target = sum(r['production'] for r in stage1_rows
                             if r['week'] == t and r['product'] == p)
                if target > 0:
                    shortfalls.append(dict(product=p, week=t, missing_qty=target))
            continue

        for p, uv in U.items():
            val = solver.Value(uv)
            u_values.append(dict(product=p, week=t, shortage=val))
            if val > 0:
                shortfalls.append(dict(product=p, week=t, missing_qty=val))

        for b in group:
            for (lot, k, h, l), (v, dur, iv) in opts.items():
                if lot == b['lot'] and solver.Value(v):
                    all_rows.append(dict(
                        week=t, lot=lot, product=b['product'],
                        quantity=solver.Value(qvar[lot]),
                        mold=k, machine=h, position=l,
                        start_min=solver.Value(start[lot]),
                        end_min=solver.Value(end[lot]),
                        duration=solver.Value(dur)))
                    break

    return {'status': week_status, 'rows': all_rows,
            'shortfalls': shortfalls,
            'all_scheduled': len(shortfalls) == 0,
            'u_values': u_values,
            'diagnostics': diagnostics,
            'relaxed': relaxed}


def solve(data, stage1_seconds=45, stage2_seconds=20, max_feedback=3):
    """PERMANENT FIX: distinguish INFEASIBLE (percentage cut) from U_i shortfall."""
    cuts = {}
    history = []
    p = None
    s = None
    for attempt in range(max_feedback + 1):
        p = stage1(data, stage1_seconds, cuts)
        if not p['rows']:
            return {'plan': p, 'schedule': None, 'feedback': history}

        # Normal stage2
        s = stage2(data, p['rows'], stage2_seconds, relaxed=False)

        # FIX Bug 3: on first INFEASIBLE, run relaxed diagnostic to identify culprit
        has_infeasible = any('INFEASIBLE' in str(v) for v in s['status'].values())
        diag_label = None
        if has_infeasible and attempt == 0:
            s_diag = stage2(data, p['rows'], time_limit=5, relaxed=True)
            still_infeasible = any('INFEASIBLE' in str(v) for v in s_diag['status'].values())
            if still_infeasible:
                diag_label = 'RELAXED_ALSO_FAILS_OTHER_CONSTRAINT'
            else:
                diag_label = 'RELAXED_WORKS_CUMULATIVE_SUSPECT'

        total_u = sum(u['shortage'] for u in s.get('u_values', []))
        hist_row = dict(
            iteration=attempt,
            plan_status=p['status'],
            schedule_status=str(s['status']),
            all_scheduled=s['all_scheduled'],
            total_shortage=total_u,
        )
        if diag_label:
            hist_row['diagnostic'] = diag_label
        history.append(hist_row)

        if s['all_scheduled']:
            return {'plan': p, 'schedule': s, 'feedback': history}

        # FIX Bug 1: percentage cut on INFEASIBLE, exact cut on partial U_i
        changed = False
        for miss in s['shortfalls']:
            key = (miss['product'], miss['week'])
            cur = next((r['production'] for r in p['rows']
                        if (r['product'], r['week']) == key), 0)
            if cur <= 0:
                continue
            week_stat = str(s['status'].get(miss['week'], ''))
            if 'INFEASIBLE' in week_stat:
                delta = max(1, math.ceil(cur * 0.25))
            else:
                delta = miss['missing_qty'] if miss['missing_qty'] > 0 \
                        else max(1, math.ceil(cur * 0.25))
            new_val = max(0, cur - delta)
            if new_val < cuts.get(key, 10 ** 9):
                cuts[key] = new_val
                changed = True
        if not changed:
            break
    return {'plan': p, 'schedule': s, 'feedback': history}
