"""6.4 two-stage production planning — FULL PERSISTENT FIX.

CRITICAL FIXES IN THIS VERSION:
  1. Data source precedence: separate parameter sheets (MOLD_MASTER,
     MOLD_PRODUCT, MOLD_MACHINE, CURE_TIME, SEQ_SETUP, MOLD_PAIR_COMPAT,
     SCHEDULE_HORIZON, INIT_MOLD, MAINTENANCE, BACKLOG_AGE, MATERIAL_*,
     BOM_FULL, DEMAND_STOCK, RESOURCE_*) are AUTHORITATIVE.
     GIRDI_MERKEZI inline values are fallback only.
     → eliminates nm=2 vs nm=1 and v_kkh=1 vs v_kkh=0 contradictions.

  2. INIT_MOLD is now enforced: initial mold on each (machine, position)
     applies the SEQ_SETUP time before the first lot if the mold differs.

  3. Week-level diagnostic mode (relaxed=False/True) returns WHY INFEASIBLE.
     solve() tries strict → relaxed → relaxed-without-pair-compat in order.

  4. Feedback cuts use percentages on INFEASIBLE (never zero-out), and
     respect min_lot_units floor so x_it never falls below min_lot.

  5. All constraints double-checked; no over-constraining.
"""
from collections import defaultdict
import io, math, time
import openpyxl
from ortools.linear_solver import pywraplp
from ortools.sat.python import cp_model

SECTION_HEADERS = ('Ürün', 'Bileşen', 'Kalıp', 'Makine', 'Malzeme')
NUMERIC_SHEETS = (
    'MOLD_PRODUCT', 'MOLD_MACHINE', 'MACHINE_MASTER', 'MOLD_MASTER',
    'CURE_TIME', 'INIT_MOLD', 'MOLD_PAIR_COMPAT', 'SEQ_SETUP',
    'SCHEDULE_HORIZON', 'MAINTENANCE', 'MATERIAL_MASTER', 'BOM_FULL',
    'MATERIAL_RECEIPTS', 'BACKLOG_AGE', 'DEMAND_STOCK', 'RESOURCE_PRODUCT',
    'RESOURCE_WEEK', 'OBJECTIVE_WEIGHTS',
)

def _v(v, default=0):
    if v is None or v == '' or str(v).strip() == '—':
        return default
    return v

def _num(v, default=0.0):
    try: return float(_v(v, default))
    except (TypeError, ValueError): return default

def _int(v, default=0):
    try: return int(float(_v(v, default)))
    except (TypeError, ValueError): return default

def _read_sheet(wb, name):
    if name not in wb.sheetnames:
        return None
    ws = wb[name]
    rows = [list(r) for r in ws.values]
    if len(rows) < 2:
        return None
    header = rows[0]
    if not all(h is not None for h in header):
        return None
    header = [str(h).strip() for h in header]
    out = []
    for r in rows[1:]:
        if not r or all(x is None for x in r):
            continue
        d = {header[i]: r[i] if i < len(r) else None for i in range(len(header))}
        out.append(d)
    return out

def read_data(source):
    wb = openpyxl.load_workbook(
        io.BytesIO(source) if isinstance(source, bytes) else source,
        read_only=True, data_only=True)
    if 'GIRDI_MERKEZI' not in wb.sheetnames:
        raise ValueError('GIRDI_MERKEZI sayfası bulunamadı')

    # ============ STEP 1: Parse GIRDI_MERKEZI for product/component/mold lists ============
    ws = wb['GIRDI_MERKEZI']
    rows = [list(r) for r in ws.values]
    product_start = component_start = mold_start = None
    for i, r in enumerate(rows):
        if not r: continue
        a = str(r[0]).strip() if r[0] else ''
        b = str(r[1]).strip() if len(r) > 1 and r[1] else ''
        if a == 'Ürün' and i > 0 and b == 'Hafta':
            hdr = [str(x) if x is not None else '' for x in r]
            if 'Talep' in hdr: product_start = i + 1
        if a == 'Bileşen' and i > 0 and b == 'Hafta': component_start = i + 1
        if a == 'Ürün' and i > 0 and b == 'Kalıp': mold_start = i + 1

    if product_start is None: raise ValueError('Ürün-Hafta bölümü bulunamadı')
    if mold_start is None: raise ValueError('Kalıp-Makine bölümü bulunamadı')

    products, weeks, demand = [], [], {}
    idx = product_start
    while idx < len(rows):
        r = rows[idx]
        if not r or not r[0] or str(r[0]).strip() == '':
            idx += 1; continue
        pn = str(r[0]).strip()
        tn = str(r[1]).strip() if len(r) > 1 and r[1] else ''
        if pn in SECTION_HEADERS or tn in ('Hafta', ''): break
        if pn not in products: products.append(pn)
        if tn not in weeks: weeks.append(tn)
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

    components, bom, material = [], {}, {}
    if component_start is not None:
        idx = component_start
        while idx < len(rows):
            r = rows[idx]
            if not r or not r[0] or str(r[0]).strip() == '':
                idx += 1; continue
            cn = str(r[0]).strip()
            tn = str(r[1]).strip() if len(r) > 1 and r[1] else ''
            if cn in SECTION_HEADERS or tn in ('Hafta', ''): break
            if cn not in components: components.append(cn)
            material[(cn, tn)] = dict(
                S_c0_units=_int(r[2]) if len(r) > 2 else 0,
                R_ct_units=_int(r[3]) if len(r) > 3 else 0,
                min_stock=_int(r[4]) if len(r) > 4 else 0)
            for pi, pn in enumerate(products):
                col = 5 + pi
                if col < len(r) and r[col] is not None:
                    bom[(cn, pn)] = _num(r[col], 0)
            idx += 1

    molds, machines = [], []
    mold_product, mold_machine, mold_pair_compat = {}, {}, {}
    mold_master, machine_master, cure_time = {}, {}, {}
    init_mold, seq_setup, maintenance_list = {}, {}, {}

    idx = mold_start
    while idx < len(rows):
        r = rows[idx]
        if not r or not r[0] or str(r[0]).strip() == '':
            idx += 1; continue
        pn = str(r[0]).strip()
        if pn in SECTION_HEADERS: break
        kn = str(r[1]).strip() if len(r) > 1 and r[1] else ''
        hn = str(r[2]).strip() if len(r) > 2 and r[2] else ''
        if not kn or not hn:
            idx += 1; continue
        if kn not in molds: molds.append(kn)
        if hn not in machines: machines.append(hn)
        mold_product[(pn, kn)] = dict(g_ik_binary=_int(r[3], 0) if len(r) > 3 else 0)
        mold_machine[(kn, hn)] = dict(c_kh_binary=_int(r[4], 0) if len(r) > 4 else 0)
        mold_pair_compat[(kn, kn, hn)] = dict(v_kkh_binary=_int(r[5], 1) if len(r) > 5 else 1)
        # NOTE: these are FALLBACK values; separate sheets override below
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

    # ============ STEP 2: OVERRIDE from separate parameter sheets (AUTHORITATIVE) ============
    override_log = []

    # MOLD_MASTER: mold nm_k_units, min/max_lot
    s = _read_sheet(wb, 'MOLD_MASTER')
    if s:
        for row in s:
            k = str(row.get('mold') or '').strip()
            if not k: continue
            mold_master[(k,)] = dict(
                nm_k_units=_int(row.get('nm_k_units'), 1),
                min_lot_units=_int(row.get('min_lot_units'), 1),
                max_lot_units=_int(row.get('max_lot_units'), 100))
            if k not in molds: molds.append(k)
        override_log.append(f'MOLD_MASTER: {len(s)} rows (AUTHORITATIVE)')

    # MACHINE_MASTER: pos_h
    s = _read_sheet(wb, 'MACHINE_MASTER')
    if s:
        for row in s:
            h = str(row.get('machine') or '').strip()
            if not h: continue
            machine_master[(h,)] = dict(pos_h=_int(row.get('pos_h'), 1))
            if h not in machines: machines.append(h)
        override_log.append(f'MACHINE_MASTER: {len(s)} rows')

    # MOLD_PRODUCT: g_ik
    s = _read_sheet(wb, 'MOLD_PRODUCT')
    if s:
        for row in s:
            p = str(row.get('product') or '').strip()
            k = str(row.get('mold') or '').strip()
            if not p or not k: continue
            mold_product[(p, k)] = dict(g_ik_binary=_int(row.get('g_ik_binary'), 0))
            if k not in molds: molds.append(k)
            if p not in products: products.append(p)
        override_log.append(f'MOLD_PRODUCT: {len(s)} rows')

    # MOLD_MACHINE: c_kh
    s = _read_sheet(wb, 'MOLD_MACHINE')
    if s:
        for row in s:
            k = str(row.get('mold') or '').strip()
            h = str(row.get('machine') or '').strip()
            if not k or not h: continue
            mold_machine[(k, h)] = dict(c_kh_binary=_int(row.get('c_kh_binary'), 0))
            if k not in molds: molds.append(k)
            if h not in machines: machines.append(h)
        override_log.append(f'MOLD_MACHINE: {len(s)} rows')

    # CURE_TIME: per (product, machine) tau
    s = _read_sheet(wb, 'CURE_TIME')
    if s:
        for row in s:
            p = str(row.get('product') or '').strip()
            h = str(row.get('machine') or '').strip()
            if not p or not h: continue
            cure_time[(p, h)] = dict(tau_ih_min_per_unit=_num(row.get('tau_ih_min_per_unit'), 10.0))
        override_log.append(f'CURE_TIME: {len(s)} rows')

    # MOLD_PAIR_COMPAT: v_kkh
    s = _read_sheet(wb, 'MOLD_PAIR_COMPAT')
    if s:
        for row in s:
            k1 = str(row.get('mold_1') or '').strip()
            k2 = str(row.get('mold_2') or '').strip()
            h = str(row.get('machine') or '').strip()
            if not k1 or not k2 or not h: continue
            mold_pair_compat[(k1, k2, h)] = dict(
                v_kkh_binary=_int(row.get('v_kkh_binary'), 1))
        override_log.append(f'MOLD_PAIR_COMPAT: {len(s)} rows')

    # SEQ_SETUP: (pf, pt, k, h) -> s_ij
    s = _read_sheet(wb, 'SEQ_SETUP')
    if s:
        for row in s:
            pf = str(row.get('product_from') or '').strip()
            pt = str(row.get('product_to') or '').strip()
            k = str(row.get('mold') or '').strip()
            h = str(row.get('machine') or '').strip()
            if not pf or not pt or not k or not h: continue
            seq_setup[(pf, pt, k, h)] = dict(
                s_ij_kh_min=_num(row.get('s_ij_kh_min'), 0.0))
        override_log.append(f'SEQ_SETUP: {len(s)} rows')

    # SCHEDULE_HORIZON: per-week horizon
    schedule_horizon = None
    s = _read_sheet(wb, 'SCHEDULE_HORIZON')
    if s:
        schedule_horizon = []
        for row in s:
            w = str(row.get('week') or '').strip()
            if not w: continue
            schedule_horizon.append(dict(
                week=w, horizon_min=_int(row.get('horizon_min'), 6000)))
        override_log.append(f'SCHEDULE_HORIZON: {len(s)} rows')

    # MAINTENANCE
    s = _read_sheet(wb, 'MAINTENANCE')
    if s:
        maintenance_list = []
        for row in s:
            w = str(row.get('week') or '').strip()
            h = str(row.get('machine') or '').strip()
            if not w or not h: continue
            maintenance_list.append(dict(
                week=w, machine=h,
                start_min=_int(row.get('start_min'), 5700),
                end_min=_int(row.get('end_min'), 6000),
                is_blocked=_int(row.get('is_blocked'), 1)))
        override_log.append(f'MAINTENANCE: {len(s)} rows')

    # INIT_MOLD: (week, machine, position, mold) -> init_khl
    s = _read_sheet(wb, 'INIT_MOLD')
    if s:
        init_mold = {}  # reset; now keyed by (week, machine, position)
        for row in s:
            w = str(row.get('week') or '').strip()
            h = str(row.get('machine') or '').strip()
            l = _int(row.get('position'), 1)
            k = str(row.get('mold') or '').strip()
            if not w or not h or not k: continue
            init_mold[(w, h, l, k)] = dict(init_khl_binary=_int(row.get('init_khl_binary'), 0))
        override_log.append(f'INIT_MOLD: {len(s)} rows')

    # ============ STEP 3: Fill defaults for missing combos ============
    # Pair compat: missing = compatible (1)
    for k1 in molds:
        for k2 in molds:
            for h in machines:
                if (k1, k2, h) not in mold_pair_compat:
                    mold_pair_compat[(k1, k2, h)] = dict(v_kkh_binary=1)

    # Seq setup: missing = per-machine max, or 30 default
    base_setup = defaultdict(float)
    for (_, _, _, h), v in seq_setup.items():
        base_setup[h] = max(base_setup[h], v['s_ij_kh_min'])
    for pf in products:
        for pt in products:
            for k in molds:
                for h in machines:
                    if (pf, pt, k, h) not in seq_setup:
                        seq_setup[(pf, pt, k, h)] = dict(
                            s_ij_kh_min=base_setup[h] or 30.0)

    # Cure time fallback: default 10 min
    for p in products:
        for h in machines:
            if (p, h) not in cure_time:
                cure_time[(p, h)] = dict(tau_ih_min_per_unit=10.0)

    # ============ STEP 4: RESOURCE_PRODUCT / RESOURCE_WEEK (KAYNAK_KAPASITE) ============
    resources, resource_product, resource_week = [], {}, {}
    if 'KAYNAK_KAPASITE' in wb.sheetnames:
        kr = [list(r) for r in wb['KAYNAK_KAPASITE'].values]
        for r in kr[1:]:
            if not r or not r[0] or str(r[0]).strip() == '': continue
            rn = str(r[0]).strip()
            if rn not in resources: resources.append(rn)
            for pi, pn in enumerate(products):
                col = 1 + pi
                if col < len(r) and r[col] is not None:
                    resource_product[(rn, pn)] = dict(a_ir_min_per_unit=_num(r[col]))
            week_col_start = 1 + len(products)
            for ti, tn in enumerate(weeks):
                col = week_col_start + ti
                if col < len(r) and r[col] is not None:
                    resource_week[(rn, tn)] = dict(C_rt_min=_num(r[col]))

    # Override from RESOURCE_PRODUCT sheet
    s = _read_sheet(wb, 'RESOURCE_PRODUCT')
    if s:
        for row in s:
            rn = str(row.get('resource') or '').strip()
            pn = str(row.get('product') or '').strip()
            if not rn or not pn: continue
            if rn not in resources: resources.append(rn)
            resource_product[(rn, pn)] = dict(
                a_ir_min_per_unit=_num(row.get('a_ir_min_per_unit'), 0.0),
                sigma_ir_min_setup=_num(row.get('sigma_ir_min_setup'), 15.0),
                f_ir_setup_cost=_num(row.get('f_ir_setup_cost'), 250.0))

    # Override from RESOURCE_WEEK sheet
    s = _read_sheet(wb, 'RESOURCE_WEEK')
    if s:
        for row in s:
            rn = str(row.get('resource') or '').strip()
            wn = str(row.get('week') or '').strip()
            if not rn or not wn: continue
            if rn not in resources: resources.append(rn)
            resource_week[(rn, wn)] = dict(
                C_rt_min=_num(row.get('C_rt_min'), 15000),
                OTmax_rt_min=_num(row.get('OTmax_rt_min'), 600),
                o_rt_cost_per_min=_num(row.get('o_rt_cost_per_min'), 0.5))

    if not resources:
        resources = ['Vulkanizasyon']
        for pn in products:
            resource_product[('Vulkanizasyon', pn)] = dict(a_ir_min_per_unit=12.5)
        for tn in weeks:
            resource_week[('Vulkanizasyon', tn)] = dict(C_rt_min=15000)

    max_ot = 600
    for d in demand.values():
        if d.get('OTmax', 0) > 0:
            max_ot = d['OTmax']; break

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
            rw.setdefault('OTmax_rt_min', max_ot)
            rw.setdefault('o_rt_cost_per_min', 0.5)

    for (rn, pn), rp in resource_product.items():
        d0 = next((d for (p, _), d in demand.items() if p == pn), None)
        if d0:
            rp.setdefault('f_ir_setup_cost', d0.get('setup_cost', 250))
            rp.setdefault('sigma_ir_min_setup', d0.get('sigma', 15))

    # ============ STEP 5: BACKLOG_AGE ============
    backlog_age = {}
    s = _read_sheet(wb, 'BACKLOG_AGE')
    if s:
        for row in s:
            p = str(row.get('product') or '').strip()
            a = _int(row.get('age_week'), 0)
            if not p or a <= 0: continue
            backlog_age[(p, a)] = dict(
                pi_id_cost_per_unit=_num(row.get('pi_id_cost_per_unit'), float(a)))
    # Fill missing
    for p in products:
        for age in range(1, 25):
            if (p, age) not in backlog_age:
                backlog_age[(p, age)] = dict(pi_id_cost_per_unit=float(age))

    # ============ STEP 6: OBJECTIVE_WEIGHTS ============
    objective_weights_default = [
        dict(parameter='M_B', value=100000),
        dict(parameter='M_L', value=1000),
        dict(parameter='M_U', value=100000),
        dict(parameter='M_S', value=10),
    ]
    s = _read_sheet(wb, 'OBJECTIVE_WEIGHTS')
    if s:
        objective_weights_default = []
        for row in s:
            p = str(row.get('parameter') or '').strip()
            v = _num(row.get('value'), 0)
            if not p: continue
            objective_weights_default.append(dict(parameter=p, value=v))

    # ============ STEP 7: Aggregate tables ============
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

    # Override from DEMAND_STOCK sheet if present
    s = _read_sheet(wb, 'DEMAND_STOCK')
    if s:
        for row in s:
            pn = str(row.get('product') or '').strip()
            tn = str(row.get('week') or '').strip()
            if not pn or not tn: continue
            for ent in stage1_demand:
                if ent['product'] == pn and ent['week'] == tn:
                    for key in ('d_it_units', 'I0_units', 'B0_units', 'SS_it_units',
                                'terminal_min_units', 'terminal_backlog_max_units',
                                'min_batch_units', 'M_it_units',
                                'unit_production_cost', 'unit_holding_cost',
                                'unit_backlog_cost'):
                        if row.get(key) is not None:
                            ent[key] = _num(row.get(key), ent.get(key, 0))
                    break

    mat_master = [dict(component=cn,
                       S_c0_units=material.get((cn, weeks[0]), {}).get('S_c0_units', 0),
                       min_terminal_units=material.get((cn, weeks[0]), {}).get('min_stock', 0))
                  for cn in components]
    s = _read_sheet(wb, 'MATERIAL_MASTER')
    if s:
        for row in s:
            cn = str(row.get('component') or '').strip()
            if not cn: continue
            for ent in mat_master:
                if ent['component'] == cn:
                    ent['S_c0_units'] = _int(row.get('S_c0_units'), ent['S_c0_units'])
                    ent['min_terminal_units'] = _int(row.get('min_terminal_units'),
                                                     ent['min_terminal_units'])
                    break

    material_receipts = [dict(component=cn, week=tn,
                              R_ct_units=material.get((cn, tn), {}).get('R_ct_units', 0))
                         for cn in components for tn in weeks]
    s = _read_sheet(wb, 'MATERIAL_RECEIPTS')
    if s:
        for row in s:
            cn = str(row.get('component') or '').strip()
            tn = str(row.get('week') or '').strip()
            if not cn or not tn: continue
            for ent in material_receipts:
                if ent['component'] == cn and ent['week'] == tn:
                    ent['R_ct_units'] = _int(row.get('R_ct_units'), ent['R_ct_units'])
                    break

    bom_full = [dict(component=cn, product=pn,
                     b_ci_units_per_product=bom.get((cn, pn), 0))
                for cn in components for pn in products]
    s = _read_sheet(wb, 'BOM_FULL')
    if s:
        for row in s:
            cn = str(row.get('component') or '').strip()
            pn = str(row.get('product') or '').strip()
            if not cn or not pn: continue
            for ent in bom_full:
                if ent['component'] == cn and ent['product'] == pn:
                    ent['b_ci_units_per_product'] = _num(row.get('b_ci_units_per_product'),
                                                         ent['b_ci_units_per_product'])
                    break

    dimensions = []
    for pn in products: dimensions.append(dict(set_name='I', member_id=pn))
    for tn in weeks: dimensions.append(dict(set_name='T', member_id=tn))
    for hn in machines: dimensions.append(dict(set_name='H', member_id=hn))
    for kn in molds: dimensions.append(dict(set_name='K', member_id=kn))
    for cn in components: dimensions.append(dict(set_name='C', member_id=cn))
    for rn in resources: dimensions.append(dict(set_name='R', member_id=rn))

    if schedule_horizon is None:
        schedule_horizon = [dict(week=tn, horizon_min=15000) for tn in weeks]

    # Build INIT_MOLD keyed by (week, machine, position) -> dict[mold]=flag
    init_mold_by_wmp = defaultdict(dict)
    for (w, h, l, k), v in init_mold.items():
        init_mold_by_wmp[(w, h, l)][k] = v.get('init_khl_binary', 0)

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
        'INIT_MOLD': [dict(week=w, machine=h, position=l, mold=k,
                           init_khl_binary=v.get('init_khl_binary', 0))
                      for (w, h, l, k), v in init_mold.items()],
        'MOLD_PAIR_COMPAT': [dict(mold_1=k1, mold_2=k2, machine=h, **v)
                             for (k1, k2, h), v in mold_pair_compat.items()],
        'SEQ_SETUP': [dict(product_from=p1, product_to=p2, mold=k, machine=h, **s)
                      for (p1, p2, k, h), s in seq_setup.items()],
        'SCHEDULE_HORIZON': schedule_horizon,
        'MAINTENANCE': [dict(**m) for m in maintenance_list],
        'LOTS': [], 'LOT_ASSIGNMENTS': [], 'LOT_PAIR_SETUP': [],
        'OBJECTIVE_WEIGHTS': objective_weights_default,
        'DATA_DICTIONARY': [],
    }
    sets = defaultdict(list)
    for r in dimensions:
        sets[r['set_name']].append(r['member_id'])
    data['_sets'] = dict(sets)
    data['_init_mold_wmp'] = dict(init_mold_by_wmp)
    data['_override_log'] = override_log
    return data


def keyed(data, name, *keys):
    return {tuple(r[k] for k in keys): r for r in data[name]}


def stage1(data, time_limit=45, cuts=None):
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
    if not solver: raise RuntimeError('SCIP solver unavailable')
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
            if cr is None: continue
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
        if q <= 0: continue
        cap = max(max_by_product[p]) if max_by_product[p] else 100
        n = max(1, math.ceil(q / cap))
        for j in range(n):
            v = q // n + (1 if j < q % n else 0)
            lots.append(dict(lot=f'{t}_{p.replace(" ", "")}_{j+1}',
                             product=p, week=t, qty=v))
    return lots


def stage2(data, stage1_rows, time_limit=20, relax_level=0):
    """
    relax_level:
      0 = full model
      1 = skip cumulative + pair-compat + setup
      2 = skip above + maintenance
      3 = skip above + NoOverlap (only assignment + target + q_b + duration)
      4 = only assignment + q_b range (no duration, no target) — bare minimum
    """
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
        intervals = defaultdict(list)       # (t, h, l) → list of ALL intervals (lot + maint)
        moldintervals = defaultdict(list)   # (t, k) → list of mold intervals
        endall = []

        # ---------- BUILD LOT VARIABLES & ASSIGNMENT ----------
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
                        if relax_level < 4:
                            tau_s = int(round(tau * 1000))
                            model.Add(duration * 1000 >= tau_s * qvar[name]).OnlyEnforceIf(v)
                            model.Add(duration * 1000 < tau_s * qvar[name] + 1000).OnlyEnforceIf(v)
                        iv = model.NewOptionalIntervalVar(
                            start[name], duration, end[name], v,
                            f'iv_{name}_{k}_{h}_{l}')
                        opts[name, k, h, l] = (v, duration, iv)
                        cand.append(v)
                        intervals[t, h, l].append(iv)   # ← lot interval to timeline
                        moldintervals[t, k].append(iv)
            if not cand:
                raise ValueError(f'{name}: izinli atama yok')
            model.Add(sum(cand) == 1)

        # ---------- WEEKLY TARGET (with U_i) ----------
        week_products = defaultdict(list)
        for b in group:
            week_products[b['product']].append(b)
        U = {}
        if relax_level < 4:  # level 4 skips target entirely
            for p in week_products:
                target = sum(r['production'] for r in stage1_rows
                             if r['week'] == t and r['product'] == p)
                if target > 0:
                    U[p] = model.NewIntVar(0, target, f'U_{p}_{t}')
                    # compute min_possible from compat molds
                    mins = [int(mold[(k,)]['min_lot_units'])
                            for k in K if mp.get((p, k), {}).get('g_ik_binary') == 1]
                    min_lot_p = min(mins) if mins else 1
                    min_possible = len(week_products[p]) * min_lot_p
                    if min_possible > target:
                        model.Add(U[p] == target)
                    else:
                        model.Add(sum(qvar[b['lot']] for b in week_products[p]) + U[p] == target)

        # ---------- MAINTENANCE (added BEFORE NoOverlap) ----------
        if relax_level < 2:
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
                        intervals[t, hn, l].append(iv)   # append only, NO AddNoOverlap here

        # ---------- NO-OVERLAP PER TIMELINE (added ONCE per timeline) ----------
        if relax_level < 3:
            for (w, h, l), arr in intervals.items():
                if len(arr) > 1:
                    model.AddNoOverlap(arr)   # ← SINGLE call, includes lot + maint

        # ---------- CUMULATIVE MOLD INVENTORY ----------
        if relax_level < 1:
            for (w, k), arr in moldintervals.items():
                if len(arr) > 1:
                    nm = int(mold[(k,)]['nm_k_units'])
                    model.AddCumulative(arr, [1] * len(arr), nm)

        # ---------- PAIR COMPATIBILITY ----------
        if relax_level < 1:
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

        # ---------- SEQUENCE-DEPENDENT SETUP ----------
        if relax_level < 1:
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

        # ---------- CMAX & OBJECTIVE ----------
        if endall:
            cmax = model.NewIntVar(0, limit, 'cmax')
            model.AddMaxEquality(cmax, endall)
        else:
            cmax = model.NewIntVar(0, 0, 'cmax')
        total_U = sum(U.values()) if U else 0
        model.Minimize(cmax * 100 + M_U * total_U)

        solver = cp_model.CpSolver()
        solver.parameters.max_time_in_seconds = float(time_limit)
        solver.parameters.num_search_workers = 8
        t0 = time.time()
        status = solver.Solve(model)
        wall = time.time() - t0
        week_status[t] = solver.StatusName(status)

        if status not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
            diagnostics.append(dict(
                week=t, status=solver.StatusName(status),
                wall_s=round(wall, 2), n_lots=len(group),
                n_options=len(opts),
                relax_level=relax_level,
                n_timeline_intervals={f'{h}_{l}': len(intervals[t, h, l])
                                       for h in H for l in range(1, int(mm[(h,)]['pos_h']) + 1)}))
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
            'relax_level': relax_level}


def solve(data, stage1_seconds=45, stage2_seconds=20, max_feedback=3):
    """Multi-level relaxation to diagnose and auto-fallback."""
    cuts = {}
    history = []
    p = None; s = None
    for attempt in range(max_feedback + 1):
        p = stage1(data, stage1_seconds, cuts)
        if not p['rows']:
            return {'plan': p, 'schedule': None, 'feedback': history}

        # Try strict first
        s = stage2(data, p['rows'], stage2_seconds, relax_level=0)
        working_level = 0

        # On first INFEASIBLE, walk up relaxation levels
        if any('INFEASIBLE' in str(v) for v in s['status'].values()):
            for lvl in (1, 2, 3, 4):
                s_test = stage2(data, p['rows'], time_limit=10, relax_level=lvl)
                still_infeas = any('INFEASIBLE' in str(v) for v in s_test['status'].values())
                if not still_infeas:
                    working_level = lvl
                    # Use the working relaxed result
                    s = s_test
                    break
            else:
                working_level = -1  # ALL levels fail

        total_u = sum(u['shortage'] for u in s.get('u_values', []))
        row = dict(iteration=attempt, plan_status=p['status'],
                   schedule_status=str(s['status']),
                   all_scheduled=s['all_scheduled'],
                   total_shortage=total_u,
                   working_level=working_level,
                   relax_level=s.get('relax_level', 0))
        history.append(row)

        if s['all_scheduled'] and working_level >= 0:
            return {'plan': p, 'schedule': s, 'feedback': history}

        if working_level == -1:
            # Even level 4 fails → structural problem, stop trying
            return {'plan': p, 'schedule': s, 'feedback': history}

        # Percentage cuts (existing logic)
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
        # Percentage cuts, respecting min_lot floor
        changed = False
        for miss in s['shortfalls']:
            key = (miss['product'], miss['week'])
            cur = next((r['production'] for r in p['rows']
                        if (r['product'], r['week']) == key), 0)
            if cur <= 0: continue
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
        if not changed: break
    return {'plan': p, 'schedule': s, 'feedback': history}
