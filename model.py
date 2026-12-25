"""6.4 İki Aşamalı Üretim Planlama ve Çizelgeleme Modeli (Denklem 1-20 uyumlu)."""
from collections import defaultdict
import io
import math
import time
import openpyxl
from ortools.linear_solver import pywraplp
from ortools.sat.python import cp_model

SECTION_HEADERS = ("Ürün", "Bileşen", "Kalıp", "Makine", "Malzeme")


def _v(v, default=0):
    if v is None or v == "" or str(v).strip() in ("—", "-", "None", "nan"):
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


def _read_sheet(wb, name):
    if name not in wb.sheetnames:
        return None
    ws = wb[name]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    if len(rows) < 2:
        return None
    header = rows[0]
    if not any(h is not None for h in header):
        return None
    clean_header = [str(h).strip() if h is not None else f"col_{i}" for i, h in enumerate(header)]
    out = []
    for r in rows[1:]:
        if not r or all(x is None for x in r):
            continue
        out.append({clean_header[i]: r[i] if i < len(r) else None for i in range(len(clean_header))})
    return out


def keyed(data, name, *keys):
    return {tuple(r[k] for k in keys): r for r in data.get(name, [])}


def _open_workbook_safe(source):
    raw = io.BytesIO(source) if isinstance(source, bytes) else source
    wb = openpyxl.load_workbook(raw, read_only=False, data_only=True)
    if wb.worksheets and all(ws.sheet_state != "visible" for ws in wb.worksheets):
        wb.worksheets[0].sheet_state = "visible"
    return wb


def read_data(source):
    wb = _open_workbook_safe(source)
    if "GIRDI_MERKEZI" not in wb.sheetnames:
        raise ValueError("GIRDI_MERKEZI sayfası bulunamadı.")

    override_log = []
    ws = wb["GIRDI_MERKEZI"]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]

    product_start = component_start = mold_start = None
    for i, r in enumerate(rows):
        if not r:
            continue
        a = str(r[0]).strip() if r[0] is not None else ""
        b = str(r[1]).strip() if len(r) > 1 and r[1] is not None else ""
        hdr = [str(x) if x is not None else "" for x in r]
        if a == "Ürün" and i > 0 and b == "Hafta" and "Talep" in hdr:
            product_start = i + 1
        if a == "Bileşen" and i > 0 and b == "Hafta":
            component_start = i + 1
        if a == "Ürün" and i > 0 and b == "Kalıp":
            mold_start = i + 1

    if product_start is None or mold_start is None:
        raise ValueError("GIRDI_MERKEZI bölüm başlıkları eksik.")

    products, weeks, demand = [], [], {}
    idx = product_start
    while idx < len(rows):
        r = rows[idx]
        if not r or r[0] is None or str(r[0]).strip() == "":
            idx += 1
            continue
        pn = str(r[0]).strip()
        tn = str(r[1]).strip() if len(r) > 1 and r[1] is not None else ""
        if pn in SECTION_HEADERS or tn in ("Hafta", ""):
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
            a_ir=_num(r[7]) if len(r) > 7 else 0.0,
            C_rt=_num(r[8]) if len(r) > 8 else 0.0,
            sigma=_num(r[9]) if len(r) > 9 else 0.0,
            OTmax=_num(r[10]) if len(r) > 10 else 0.0,
            prod_cost=_num(r[11]) if len(r) > 11 else 0.0,
            hold_cost=_num(r[12]) if len(r) > 12 else 0.0,
            setup_cost=_num(r[13]) if len(r) > 13 else 0.0,
            priority=_int(r[14], 1) if len(r) > 14 else 1,
        )
        idx += 1

    components, bom, material = [], {}, {}
    if component_start is not None:
        idx = component_start
        while idx < len(rows):
            r = rows[idx]
            if not r or r[0] is None or str(r[0]).strip() == "":
                idx += 1
                continue
            cn = str(r[0]).strip()
            tn = str(r[1]).strip() if len(r) > 1 and r[1] is not None else ""
            if cn in SECTION_HEADERS or tn in ("Hafta", ""):
                break
            if cn not in components:
                components.append(cn)
            material[(cn, tn)] = dict(
                S_c0_units=_int(r[2]) if len(r) > 2 else 0,
                R_ct_units=_int(r[3]) if len(r) > 3 else 0,
                min_stock=_int(r[4]) if len(r) > 4 else 0,
            )
            for pi, pn in enumerate(products):
                col = 5 + pi
                if col < len(r) and r[col] is not None:
                    bom[(cn, pn)] = _num(r[col], 0.0)
            idx += 1

    molds, machines = [], []
    mold_product, mold_machine, mold_pair_compat = {}, {}, {}
    mold_master, machine_master, cure_time = {}, {}, {}
    init_mold_entries, seq_setup, maintenance_list = [], {}, []

    idx = mold_start
    while idx < len(rows):
        r = rows[idx]
        if not r or r[0] is None or str(r[0]).strip() == "":
            idx += 1
            continue
        pn = str(r[0]).strip()
        if pn in SECTION_HEADERS:
            break
        kn = str(r[1]).strip() if len(r) > 1 and r[1] is not None else ""
        hn = str(r[2]).strip() if len(r) > 2 and r[2] is not None else ""
        if not kn or not hn:
            idx += 1
            continue
        if kn not in molds:
            molds.append(kn)
        if hn not in machines:
            machines.append(hn)
        mold_product[(pn, kn)] = {"g_ik_binary": _int(r[3], 0) if len(r) > 3 else 0}
        mold_machine[(kn, hn)] = {"c_kh_binary": _int(r[4], 0) if len(r) > 4 else 0}
        mold_pair_compat[(kn, kn, hn)] = {"v_kkh_binary": _int(r[5], 1) if len(r) > 5 else 1}
        mold_master[(kn,)] = dict(
            nm_k_units=_int(r[6], 1) if len(r) > 6 else 1,
            min_lot_units=_int(r[9], 10) if len(r) > 9 else 10,
            max_lot_units=_int(r[10], 110) if len(r) > 10 else 110,
        )
        machine_master[(hn,)] = dict(pos_h=_int(r[7], 2) if len(r) > 7 else 2)
        cure_time[(pn, hn)] = dict(tau_ih_min_per_unit=_num(r[8], 12.5) if len(r) > 8 else 12.5)
        seq_setup[(pn, pn, kn, hn)] = dict(s_ij_kh_min=_num(r[12], 0.0) if len(r) > 12 else 0.0)
        idx += 1

    overrides = [
        ("MOLD_MASTER", lambda row: mold_master.__setitem__(
            (str(row["mold"]).strip(),),
            dict(
                nm_k_units=max(1, _int(row.get("nm_k_units"), 1)),
                min_lot_units=max(1, _int(row.get("min_lot_units"), 10)),
                max_lot_units=max(10, _int(row.get("max_lot_units"), 110)),
            ),
        )),
        ("MACHINE_MASTER", lambda row: machine_master.__setitem__(
            (str(row["machine"]).strip(),),
            dict(pos_h=max(1, _int(row.get("pos_h"), 2))),
        )),
        ("MOLD_PRODUCT", lambda row: mold_product.__setitem__(
            (str(row["product"]).strip(), str(row["mold"]).strip()),
            {"g_ik_binary": _int(row.get("g_ik_binary"), 0)},
        )),
        ("MOLD_MACHINE", lambda row: mold_machine.__setitem__(
            (str(row["mold"]).strip(), str(row["machine"]).strip()),
            {"c_kh_binary": _int(row.get("c_kh_binary"), 0)},
        )),
        ("CURE_TIME", lambda row: cure_time.__setitem__(
            (str(row["product"]).strip(), str(row["machine"]).strip()),
            {"tau_ih_min_per_unit": _num(row.get("tau_ih_min_per_unit"), 12.5)},
        )),
        ("MOLD_PAIR_COMPAT", lambda row: mold_pair_compat.__setitem__(
            (str(row["mold_1"]).strip(), str(row["mold_2"]).strip(), str(row["machine"]).strip()),
            {"v_kkh_binary": _int(row.get("v_kkh_binary"), 1)},
        )),
        ("SEQ_SETUP", lambda row: seq_setup.__setitem__(
            (
                str(row["product_from"]).strip(),
                str(row["product_to"]).strip(),
                str(row["mold"]).strip(),
                str(row["machine"]).strip(),
            ),
            {"s_ij_kh_min": _num(row.get("s_ij_kh_min"), 0.0)},
        )),
    ]
    for sheet, fn in overrides:
        s = _read_sheet(wb, sheet)
        if s:
            for row in s:
                try:
                    fn(row)
                except Exception:
                    continue
            override_log.append(f"{sheet}: {len(s)} satır (OTORİTER)")

    s = _read_sheet(wb, "INIT_MOLD")
    if s:
        init_mold_entries = [
            dict(
                week=str(row.get("week") or "").strip(),
                machine=str(row.get("machine") or "").strip(),
                position=_int(row.get("position"), 1),
                mold=str(row.get("mold") or "").strip(),
                init_khl_binary=_int(row.get("init_khl_binary"), 0),
            )
            for row in s
            if row.get("week") and row.get("machine") and row.get("mold")
        ]
        override_log.append(f"INIT_MOLD: {len(init_mold_entries)} satır")

    schedule_horizon = []
    s = _read_sheet(wb, "SCHEDULE_HORIZON")
    if s:
        for row in s:
            w = str(row.get("week") or "").strip()
            if w:
                schedule_horizon.append(dict(
                    week=w,
                    horizon_min=max(600, _int(row.get("horizon_min"), 6000)),
                    slot_min=max(1, _int(row.get("slot_min"), 60)),
                    big_M_time_min=max(1000, _int(row.get("big_M_time_min"), 12000)),
                ))
        override_log.append(f"SCHEDULE_HORIZON: {len(schedule_horizon)} satır")
    else:
        schedule_horizon = [dict(week=t, horizon_min=6000, slot_min=60, big_M_time_min=12000) for t in weeks]

    s = _read_sheet(wb, "MAINTENANCE")
    if s:
        for row in s:
            w = str(row.get("week") or "").strip()
            h = str(row.get("machine") or "").strip()
            if w and h:
                maintenance_list.append(dict(
                    week=w,
                    machine=h,
                    start_min=_int(row.get("start_min"), 5700),
                    end_min=_int(row.get("end_min"), 6000),
                    is_blocked=_int(row.get("is_blocked"), 1),
                ))
        override_log.append(f"MAINTENANCE: {len(maintenance_list)} satır")

    for k1 in molds:
        for k2 in molds:
            for h in machines:
                mold_pair_compat.setdefault((k1, k2, h), {"v_kkh_binary": 1})
    for pf in products:
        for pt in products:
            for k in molds:
                for h in machines:
                    seq_setup.setdefault((pf, pt, k, h), {"s_ij_kh_min": 0.0 if pf == pt else 30.0})
    for p in products:
        for h in machines:
            cure_time.setdefault((p, h), {"tau_ih_min_per_unit": 12.5})

    resources, resource_product, resource_week = [], {}, {}
    s = _read_sheet(wb, "RESOURCE_PRODUCT")
    if s:
        for row in s:
            rn = str(row.get("resource") or "").strip()
            pn = str(row.get("product") or "").strip()
            if rn and pn:
                if rn not in resources:
                    resources.append(rn)
                resource_product[(rn, pn)] = dict(
                    a_ir_min_per_unit=_num(row.get("a_ir_min_per_unit"), 0.0),
                    sigma_ir_min_setup=_num(row.get("sigma_ir_min_setup"), 15.0),
                    f_ir_setup_cost=_num(row.get("f_ir_setup_cost"), 100.0),
                )
    s = _read_sheet(wb, "RESOURCE_WEEK")
    if s:
        for row in s:
            rn = str(row.get("resource") or "").strip()
            wn = str(row.get("week") or "").strip()
            if rn and wn:
                if rn not in resources:
                    resources.append(rn)
                resource_week[(rn, wn)] = dict(
                    C_rt_min=_num(row.get("C_rt_min"), 15000.0),
                    OTmax_rt_min=_num(row.get("OTmax_rt_min"), 600.0),
                    o_rt_cost_per_min=_num(row.get("o_rt_cost_per_min"), 1.7),
                )

    backlog_age = {}
    s = _read_sheet(wb, "BACKLOG_AGE")
    if s:
        for row in s:
            p = str(row.get("product") or "").strip()
            a = _int(row.get("age_week"), 0)
            if p and a > 0:
                backlog_age[(p, a)] = {"pi_id_cost_per_unit": _num(row.get("pi_id_cost_per_unit"), float(a))}
    for p in products:
        for age in range(1, 25):
            backlog_age.setdefault((p, age), {"pi_id_cost_per_unit": float(age)})

    weights_default = [
        {"parameter": "M_B", "value": 100000.0},
        {"parameter": "M_L", "value": 1000.0},
        {"parameter": "M_U", "value": 100000.0},
        {"parameter": "lambda", "value": 1.0},
        {"parameter": "mu", "value": 20.0},
        {"parameter": "big_M_time", "value": 12000.0},
    ]
    s = _read_sheet(wb, "OBJECTIVE_WEIGHTS")
    if s:
        w_map = {r["parameter"]: r["value"] for r in weights_default}
        for row in s:
            p = str(row.get("parameter") or "").strip()
            if p:
                w_map[p] = _num(row.get("value"), w_map.get(p, 0.0))
        weights_default = [{"parameter": k, "value": v} for k, v in w_map.items()]

    max_per_product = defaultdict(int)
    for (pn, _), d in demand.items():
        max_per_product[pn] += d["d_it_units"]

    stage1_demand = []
    for pn in products:
        for ti, tn in enumerate(weeks):
            d = demand.get((pn, tn), {})
            stage1_demand.append(dict(
                product=pn,
                week=tn,
                d_it_units=d.get("d_it_units", 0),
                I0_units=d.get("I0_units", 0) if ti == 0 else 0,
                B0_units=d.get("B0_units", 0) if ti == 0 else 0,
                SS_it_units=d.get("SS_it_units", 0),
                M_it_units=max(d.get("M_it_units", 0), max_per_product[pn] + 500),
                min_batch_units=10,
                terminal_min_units=0,
                terminal_backlog_max_units=10**6,
                unit_production_cost=d.get("prod_cost", 180.0),
                unit_holding_cost=d.get("hold_cost", 2.5),
                unit_backlog_cost=d.get("backlog_cost", 50.0),
                priority_Pi=d.get("priority", 1),
            ))

    s = _read_sheet(wb, "DEMAND_STOCK")
    if s:
        ds_map = {(e["product"], e["week"]): e for e in stage1_demand}
        for row in s:
            key = (str(row.get("product") or "").strip(), str(row.get("week") or "").strip())
            if key in ds_map:
                ent = ds_map[key]
                for k in (
                    "d_it_units", "I0_units", "B0_units", "SS_it_units",
                    "terminal_min_units", "terminal_backlog_max_units",
                    "min_batch_units", "M_it_units", "priority_Pi",
                    "unit_production_cost", "unit_holding_cost", "unit_backlog_cost",
                ):
                    if row.get(k) is not None:
                        ent[k] = _num(row.get(k), ent[k])

    mat_master = [
        dict(
            component=cn,
            S_c0_units=material.get((cn, weeks[0]), {}).get("S_c0_units", 0),
            min_terminal_units=material.get((cn, weeks[0]), {}).get("min_stock", 0),
        )
        for cn in components
    ]
    s = _read_sheet(wb, "MATERIAL_MASTER")
    if s:
        mm_map = {e["component"]: e for e in mat_master}
        for row in s:
            cn = str(row.get("component") or "").strip()
            if cn in mm_map:
                mm_map[cn]["S_c0_units"] = _int(row.get("S_c0_units"), mm_map[cn]["S_c0_units"])
                mm_map[cn]["min_terminal_units"] = _int(row.get("min_terminal_units"), mm_map[cn]["min_terminal_units"])

    material_receipts = [
        dict(component=cn, week=tn, R_ct_units=material.get((cn, tn), {}).get("R_ct_units", 0))
        for cn in components
        for tn in weeks
    ]
    s = _read_sheet(wb, "MATERIAL_RECEIPTS")
    if s:
        mr_map = {(e["component"], e["week"]): e for e in material_receipts}
        for row in s:
            key = (str(row.get("component") or "").strip(), str(row.get("week") or "").strip())
            if key in mr_map:
                mr_map[key]["R_ct_units"] = _int(row.get("R_ct_units"), mr_map[key]["R_ct_units"])

    bom_full = [
        dict(component=cn, product=pn, b_ci_units_per_product=bom.get((cn, pn), 0.0))
        for cn in components
        for pn in products
    ]
    s = _read_sheet(wb, "BOM_FULL")
    if s:
        bf_map = {(e["component"], e["product"]): e for e in bom_full}
        for row in s:
            key = (str(row.get("component") or "").strip(), str(row.get("product") or "").strip())
            if key in bf_map:
                bf_map[key]["b_ci_units_per_product"] = _num(
                    row.get("b_ci_units_per_product"), bf_map[key]["b_ci_units_per_product"]
                )

    lots_sheet = _read_sheet(wb, "LOTS") or []
    lot_assignments_sheet = _read_sheet(wb, "LOT_ASSIGNMENTS") or []
    lot_pair_setup_sheet = _read_sheet(wb, "LOT_PAIR_SETUP") or []

    dimensions = (
        [{"set_name": "I", "member_id": p} for p in products]
        + [{"set_name": "T", "member_id": t} for t in weeks]
        + [{"set_name": "H", "member_id": h} for h in machines]
        + [{"set_name": "K", "member_id": k} for k in molds]
        + [{"set_name": "C", "member_id": c} for c in components]
        + [{"set_name": "R", "member_id": r} for r in resources]
    )

    init_mold_by_wmp = defaultdict(dict)
    for e in init_mold_entries:
        init_mold_by_wmp[(e["week"], e["machine"], e["position"])][e["mold"]] = e["init_khl_binary"]

    return {
        "DIMENSIONS": dimensions,
        "DEMAND_STOCK": stage1_demand,
        "RESOURCE_PRODUCT": [{"resource": r, "product": p, **rp} for (r, p), rp in resource_product.items()],
        "RESOURCE_WEEK": [{"resource": r, "week": t, **rw} for (r, t), rw in resource_week.items()],
        "BACKLOG_AGE": [{"product": p, "age_week": a, **ba} for (p, a), ba in backlog_age.items()],
        "MATERIAL_MASTER": mat_master,
        "BOM_FULL": bom_full,
        "MATERIAL_RECEIPTS": material_receipts,
        "MOLD_PRODUCT": [{"product": p, "mold": k, **mp} for (p, k), mp in mold_product.items()],
        "MOLD_MACHINE": [{"mold": k, "machine": h, **mm} for (k, h), mm in mold_machine.items()],
        "MACHINE_MASTER": [{"machine": h, **mm} for (h,), mm in machine_master.items()],
        "MOLD_MASTER": [{"mold": k, **mm} for (k,), mm in mold_master.items()],
        "CURE_TIME": [{"product": p, "machine": h, **ct} for (p, h), ct in cure_time.items()],
        "INIT_MOLD": init_mold_entries,
        "MOLD_PAIR_COMPAT": [{"mold_1": k1, "mold_2": k2, "machine": h, **v} for (k1, k2, h), v in mold_pair_compat.items()],
        "SEQ_SETUP": [{"product_from": p1, "product_to": p2, "mold": k, "machine": h, **s} for (p1, p2, k, h), s in seq_setup.items()],
        "SCHEDULE_HORIZON": schedule_horizon,
        "MAINTENANCE": maintenance_list,
        "LOTS": lots_sheet,
        "LOT_ASSIGNMENTS": lot_assignments_sheet,
        "LOT_PAIR_SETUP": lot_pair_setup_sheet,
        "OBJECTIVE_WEIGHTS": weights_default,
        "_sets": {
            "I": products,
            "T": weeks,
            "H": machines,
            "K": molds,
            "C": components,
            "R": resources,
        },
        "_init_mold_wmp": dict(init_mold_by_wmp),
        "_override_log": override_log,
    }


def stage1(data, time_limit=45, cuts=None, allow_mat_shortage=False, relax_terminal=False):
    sets = data["_sets"]
    P, T, R, C = sets["I"], sets["T"], sets["R"], sets["C"]
    D = keyed(data, "DEMAND_STOCK", "product", "week")
    A = keyed(data, "RESOURCE_PRODUCT", "resource", "product")
    CAP = keyed(data, "RESOURCE_WEEK", "resource", "week")
    BOM = keyed(data, "BOM_FULL", "component", "product")
    MAT = keyed(data, "MATERIAL_MASTER", "component")
    REC = keyed(data, "MATERIAL_RECEIPTS", "component", "week")
    AGE = keyed(data, "BACKLOG_AGE", "product", "age_week")
    W = {r["parameter"]: r["value"] for r in data["OBJECTIVE_WEIGHTS"]}

    solver = pywraplp.Solver.CreateSolver("SCIP")
    if not solver:
        raise RuntimeError("SCIP çözücüsü bulunamadı.")
    solver.SetTimeLimit(int(time_limit * 1000))
    INF = solver.infinity()

    x, I, B, y, ot, S, mat_short = {}, {}, {}, {}, {}, {}, {}
    cohort, served = {}, {}

    for p in P:
        for ti, t in enumerate(T):
            d = D.get((p, t), {})
            cap_x = max(_int(d.get("M_it_units"), 10000), 10000)
            x[p, t] = solver.IntVar(0, cap_x, f"x_{p}_{t}")
            I[p, t] = solver.IntVar(0, INF, f"I_{p}_{t}")
            B[p, t] = solver.IntVar(0, INF, f"B_{p}_{t}")
            y[p, t] = solver.BoolVar(f"y_{p}_{t}")
            solver.Add(x[p, t] <= cap_x * y[p, t])
            min_b = _num(d.get("min_batch_units"), 0)
            if cuts and (p, t) in cuts:
                cut_val = max(0, _int(cuts[p, t], cap_x))
                solver.Add(x[p, t] <= cut_val)
                if cut_val < min_b:
                    min_b = 0
            solver.Add(x[p, t] >= min_b * y[p, t])

            prevI = I[p, T[ti - 1]] if ti > 0 else _num(d.get("I0_units"), 0)
            prevB = B[p, T[ti - 1]] if ti > 0 else _num(d.get("B0_units"), 0)
            solver.Add(I[p, t] - B[p, t] == prevI - prevB + x[p, t] - _num(d.get("d_it_units"), 0))
            if not relax_terminal:
                solver.Add(I[p, t] >= _num(d.get("SS_it_units"), 0))

            if ti == len(T) - 1 and not relax_terminal:
                solver.Add(I[p, t] >= _num(d.get("terminal_min_units"), 0))
                t_bmax = _num(d.get("terminal_backlog_max_units"), 10**6)
                if t_bmax < 10**6:
                    solver.Add(B[p, t] <= t_bmax)

    for p in P:
        origins = [-1] + list(range(len(T)))
        d0 = D.get((p, T[0]), {})
        for ti, t in enumerate(T):
            active = [o for o in origins if o <= ti]
            for o in active:
                original = _int(d0.get("B0_units"), 0) if o == -1 else _int(D.get((p, T[o]), {}).get("d_it_units"), 0)
                cohort[p, o, ti] = solver.IntVar(0, max(original, 0), f"L_{p}_{o}_{t}")
                served[p, o, ti] = solver.IntVar(0, max(original, 0), f"F_{p}_{o}_{t}")
                prev = original if (o == ti or (o == -1 and ti == 0)) else cohort[p, o, ti - 1]
                solver.Add(cohort[p, o, ti] + served[p, o, ti] == prev)
            solver.Add(B[p, t] == solver.Sum(cohort[p, o, ti] for o in active))
            prior_stock = _num(d0.get("I0_units"), 0) if ti == 0 else I[p, T[ti - 1]]
            solver.Add(solver.Sum(served[p, o, ti] for o in active) == prior_stock + x[p, t] - I[p, t])

    for r in R:
        for t in T:
            cr = CAP.get((r, t))
            if cr is None:
                continue
            ot_cap = _num(cr.get("OTmax_rt_min"), 600) * (5.0 if relax_terminal else 1.0)
            ot[r, t] = solver.NumVar(0, ot_cap, f"OT_{r}_{t}")
            solver.Add(
                solver.Sum(
                    _num(A.get((r, p), {}).get("a_ir_min_per_unit"), 0) * x[p, t]
                    + _num(A.get((r, p), {}).get("sigma_ir_min_setup"), 0) * y[p, t]
                    for p in P
                )
                <= _num(cr.get("C_rt_min"), 15000) + ot[r, t]
            )

    for c in C:
        for ti, t in enumerate(T):
            S[c, t] = solver.NumVar(0, INF, f"S_{c}_{t}")
            mat_short[c, t] = solver.NumVar(0, INF if allow_mat_shortage else 0, f"MS_{c}_{t}")
            m0 = MAT.get((c,), {})
            prev = S[c, T[ti - 1]] if ti > 0 else _num(m0.get("S_c0_units"), 0)
            solver.Add(
                S[c, t]
                == prev
                + _num(REC.get((c, t), {}).get("R_ct_units"), 0)
                + mat_short[c, t]
                - solver.Sum(_num(BOM.get((c, p), {}).get("b_ci_units_per_product"), 0) * x[p, t] for p in P)
            )
            if ti == len(T) - 1 and not relax_terminal:
                solver.Add(S[c, t] >= _num(m0.get("min_terminal_units"), 0))

    M_B = _num(W.get("M_B"), 100000.0)
    M_L = _num(W.get("M_L"), 1000.0)

    obj_terms = []
    for p in P:
        for ti, t in enumerate(T):
            d = D.get((p, t), {})
            prio = _num(d.get("priority_Pi"), 1.0)
            for o in [-1] + list(range(ti + 1)):
                age_w = (ti + 2) if o == -1 else (ti - o + 1)
                pi_val = _num(AGE.get((p, age_w), {}).get("pi_id_cost_per_unit"), float(age_w))
                obj_terms.append(M_L * prio * pi_val * cohort[p, o, ti])
            obj_terms.append(_num(d.get("unit_production_cost"), 180.0) * x[p, t])
            obj_terms.append(_num(d.get("unit_holding_cost"), 2.5) * I[p, t])
            obj_terms.append((M_B + _num(d.get("unit_backlog_cost"), 50.0)) * B[p, t])
            obj_terms.append(solver.Sum(_num(A.get((r, p), {}).get("f_ir_setup_cost"), 100.0) * y[p, t] for r in R))

    for (r, t), var in ot.items():
        obj_terms.append(_num(CAP.get((r, t), {}).get("o_rt_cost_per_min"), 1.7) * var)

    for (c, t), var in mat_short.items():
        obj_terms.append(M_B * 10.0 * var)

    solver.Minimize(solver.Sum(obj_terms))
    status = solver.Solve()
    label = {
        solver.OPTIMAL: "OPTIMAL",
        solver.FEASIBLE: "FEASIBLE",
        solver.INFEASIBLE: "INFEASIBLE",
        solver.UNBOUNDED: "UNBOUNDED",
    }.get(status, str(status))

    if status not in (solver.OPTIMAL, solver.FEASIBLE):
        return {
            "status": label,
            "rows": [],
            "material": [],
            "material_shortage": [],
            "capacity": [],
            "backlog_cohorts": [],
        }

    rows = [
        dict(
            product=p,
            week=t,
            production=round(x[p, t].solution_value()),
            inventory=round(I[p, t].solution_value()),
            backlog=round(B[p, t].solution_value()),
            setup=round(y[p, t].solution_value()),
        )
        for p in P
        for t in T
    ]
    material = [{"component": c, "week": t, "stock": S[c, t].solution_value()} for c in C for t in T]
    material_shortage = [
        {"component": c, "week": t, "shortage": mat_short[c, t].solution_value()}
        for c in C
        for t in T
        if mat_short[c, t].solution_value() > 1e-6
    ]
    capacity = [
        {
            "resource": r,
            "week": t,
            "overtime": ot[r, t].solution_value() if (r, t) in ot else 0.0,
            "capacity": _num(CAP.get((r, t), {}).get("C_rt_min"), 0.0),
        }
        for r in R
        for t in T
    ]
    cohorts_out = [
        dict(
            product=p,
            week=t,
            origin="INITIAL" if o == -1 else T[o],
            age=(ti + 2) if o == -1 else (ti - o + 1),
            outstanding=round(cohort[p, o, ti].solution_value()),
            fulfilled=round(served[p, o, ti].solution_value()),
        )
        for p in P
        for ti, t in enumerate(T)
        for o in [-1] + list(range(ti + 1))
    ]
    return {
        "status": label,
        "objective": solver.Objective().Value(),
        "rows": rows,
        "material": material,
        "material_shortage": material_shortage,
        "capacity": capacity,
        "backlog_cohorts": cohorts_out,
        "relaxed_material": allow_mat_shortage,
        "relaxed_terminal": relax_terminal,
    }


def build_lots(stage1_rows, data):
    compat = keyed(data, "MOLD_PRODUCT", "product", "mold")
    moldmaster = keyed(data, "MOLD_MASTER", "mold")
    lots = []
    for row in stage1_rows:
        p, t, q = row["product"], row["week"], _int(row["production"], 0)
        if q <= 0:
            continue
        compat_molds = [k for k in data["_sets"]["K"] if compat.get((p, k), {}).get("g_ik_binary") == 1]
        max_cap = max((_int(moldmaster[(k,)].get("max_lot_units"), 110) for k in compat_molds), default=110)
        min_cap = min((_int(moldmaster[(k,)].get("min_lot_units"), 10) for k in compat_molds), default=10)

        n = max(1, math.ceil(q / max(max_cap, 1)))
        for j in range(n):
            v = q // n + (1 if j < q % n else 0)
            lots.append(dict(
                lot=f"{t}_{p.replace(' ', '')}_{j + 1}",
                product=p,
                week=t,
                qty=v,
                min_qty=min_cap,
                max_qty=max_cap,
            ))
    return lots


def stage2(
    data,
    stage1_rows,
    time_limit=20,
    allow_drop_lots=False,
    enforce_pair_compat=True,
    enforce_seq_setup=True,
    enforce_lot_bounds=True,
    horizon_scale=1.0,
):
    lots = build_lots(stage1_rows, data)
    sets = data["_sets"]
    H, K, T = sets["H"], sets["K"], sets["T"]

    mp = keyed(data, "MOLD_PRODUCT", "product", "mold")
    mh = keyed(data, "MOLD_MACHINE", "mold", "machine")
    ct = keyed(data, "CURE_TIME", "product", "machine")
    mm = keyed(data, "MACHINE_MASTER", "machine")
    mold = keyed(data, "MOLD_MASTER", "mold")
    hor = keyed(data, "SCHEDULE_HORIZON", "week")
    pair = keyed(data, "MOLD_PAIR_COMPAT", "mold_1", "mold_2", "machine")
    seq = keyed(data, "SEQ_SETUP", "product_from", "product_to", "mold", "machine")
    maintenance = data.get("MAINTENANCE") or []
    init_wmp = data.get("_init_mold_wmp") or {}
    W = {r["parameter"]: r["value"] for r in data["OBJECTIVE_WEIGHTS"]}

    M_U = _num(W.get("M_U"), 100000.0)
    lam = _num(W.get("lambda"), 1.0)
    mu = _num(W.get("mu"), 20.0)

    all_rows, week_status, shortfalls, u_values, diagnostics = [], {}, [], [], []

    for t in T:
        group = [b for b in lots if b["week"] == t]
        if not group:
            week_status[t] = "EMPTY"
            continue

        h_info = hor.get((t,), {"horizon_min": 6000, "slot_min": 60, "big_M_time_min": 12000})
        limit = int(math.ceil(_num(h_info.get("horizon_min"), 6000) * horizon_scale))
        slot_min = max(1, int(_num(h_info.get("slot_min"), 60)))
        big_M = max(limit * 2, int(_num(h_info.get("big_M_time_min"), 12000)))

        model = cp_model.CpModel()
        opts, start, end, qvar, active_lot = {}, {}, {}, {}, {}
        intervals = defaultdict(list)
        mold_intervals = defaultdict(list)
        setup_terms = []
        end_vars = []

        for b in group:
            name = b["lot"]
            start[name] = model.NewIntVar(0, limit, f"st_{name}")
            end[name] = model.NewIntVar(0, limit, f"ct_{name}")
            active_lot[name] = model.NewBoolVar(f"act_{name}")
            if not allow_drop_lots:
                model.Add(active_lot[name] == 1)

            compat_molds = [k for k in K if mp.get((b["product"], k), {}).get("g_ik_binary") == 1]
            if not compat_molds:
                compat_molds = list(K)
            maxq = max(_int(mold[(k,)].get("max_lot_units"), 110) for k in compat_molds)
            qvar[name] = model.NewIntVar(0, max(maxq, b["qty"]), f"q_{name}")
            model.Add(qvar[name] <= b["qty"]).OnlyEnforceIf(active_lot[name])
            model.Add(qvar[name] == 0).OnlyEnforceIf(active_lot[name].Not())

            cand = []
            for k in compat_molds:
                nm_k = max(1, _int(mold[(k,)].get("nm_k_units"), 1))
                for h in H:
                    if mh.get((k, h), {}).get("c_kh_binary") != 1:
                        continue
                    pos = max(1, _int(mm.get((h,), {}).get("pos_h"), 2))
                    tau = _num(ct.get((b["product"], h), {}).get("tau_ih_min_per_unit"), 12.5)
                    if tau <= 0:
                        continue
                    for l in range(1, pos + 1):
                        v = model.NewBoolVar(f"a_{name}_{k}_{h}_{l}")
                        init_flag = init_wmp.get((t, h, l), {}).get(k, 0)
                        eta_val = 0 if init_flag == 1 else int(round(_num(seq.get((b["product"], b["product"], k, h), {}).get("s_ij_kh_min"), 0.0)))

                        if enforce_lot_bounds:
                            q_min_kl = _int(mold[(k,)].get("min_lot_units"), 10)
                            q_max_kl = _int(mold[(k,)].get("max_lot_units"), 110)
                            if b["qty"] >= q_min_kl:
                                model.Add(qvar[name] >= q_min_kl).OnlyEnforceIf(v)
                            model.Add(qvar[name] <= q_max_kl).OnlyEnforceIf(v)

                        dur_est = max(1, int(math.ceil(tau * b["qty"] + eta_val)))
                        dur = model.NewIntVar(0, max(limit, dur_est), f"dur_{name}_{k}_{h}_{l}")
                        tau_scaled = int(round(tau * 1000))
                        model.Add(dur * 1000 >= tau_scaled * qvar[name] + eta_val * 1000).OnlyEnforceIf(v)
                        model.Add(dur * 1000 < tau_scaled * qvar[name] + (eta_val + 1) * 1000).OnlyEnforceIf(v)

                        iv = model.NewOptionalIntervalVar(start[name], dur, end[name], v, f"iv_{name}_{k}_{h}_{l}")
                        opts[name, k, h, l] = (v, dur, iv)
                        cand.append(v)
                        intervals[t, h, l].append(iv)
                        mold_intervals[(t, k, nm_k)].append(iv)

            if not cand:
                for k in K:
                    nm_k = max(1, _int(mold[(k,)].get("nm_k_units"), 1))
                    for h in H:
                        pos = max(1, _int(mm.get((h,), {}).get("pos_h"), 2))
                        tau = max(1.0, _num(ct.get((b["product"], h), {}).get("tau_ih_min_per_unit"), 12.5))
                        for l in range(1, pos + 1):
                            v = model.NewBoolVar(f"fb_{name}_{k}_{h}_{l}")
                            dur = model.NewIntVar(0, max(limit, int(math.ceil(tau * b["qty"]))), f"dur_{name}_{k}_{h}_{l}")
                            iv = model.NewOptionalIntervalVar(start[name], dur, end[name], v, f"iv_{name}_{k}_{h}_{l}")
                            opts[name, k, h, l] = (v, dur, iv)
                            cand.append(v)
                            intervals[t, h, l].append(iv)
                            mold_intervals[(t, k, nm_k)].append(iv)

            model.Add(sum(cand) == active_lot[name])
            end_expr = model.NewIntVar(0, limit, f"end_act_{name}")
            model.Add(end_expr == end[name]).OnlyEnforceIf(active_lot[name])
            model.Add(end_expr == 0).OnlyEnforceIf(active_lot[name].Not())
            end_vars.append(end_expr)

        if horizon_scale <= 1.0:
            for row in maintenance:
                if row.get("week") != t or not row.get("is_blocked"):
                    continue
                hn = row.get("machine")
                s_min, e_min = _int(row.get("start_min"), 0), _int(row.get("end_min"), 0)
                if 0 <= s_min < e_min <= limit:
                    pos = max(1, _int(mm.get((hn,), {}).get("pos_h"), 2))
                    for l in range(1, pos + 1):
                        iv = model.NewIntervalVar(s_min, e_min - s_min, e_min, f"maint_{t}_{hn}_{l}")
                        intervals[t, hn, l].append(iv)

        for (_, _, _), arr in intervals.items():
            if len(arr) > 1:
                model.AddNoOverlap(arr)

        for (_, k, nm_k), arr in mold_intervals.items():
            if len(arr) > 1:
                model.AddCumulative(arr, [1] * len(arr), nm_k)

        if enforce_pair_compat:
            for h in H:
                pos = max(1, _int(mm.get((h,), {}).get("pos_h"), 2))
                for ai in range(len(group)):
                    for bi in range(ai + 1, len(group)):
                        a, b = group[ai], group[bi]
                        for ka in K:
                            for kb in K:
                                if pair.get((ka, kb, h), {}).get("v_kkh_binary", 1) == 1:
                                    continue
                                va = [opts[a["lot"], ka, h, l][0] for l in range(1, pos + 1) if (a["lot"], ka, h, l) in opts]
                                vb = [opts[b["lot"], kb, h, l][0] for l in range(1, pos + 1) if (b["lot"], kb, h, l) in opts]
                                if not va or not vb:
                                    continue
                                both = model.NewBoolVar(f"pcompat_{h}_{ai}_{bi}_{ka}_{kb}")
                                model.Add(both <= sum(va))
                                model.Add(both <= sum(vb))
                                model.Add(both >= sum(va) + sum(vb) - 1)
                                order = model.NewBoolVar(f"pord_{h}_{ai}_{bi}_{ka}_{kb}")
                                model.Add(start[b["lot"]] >= end[a["lot"]]).OnlyEnforceIf([both, order])
                                model.Add(start[a["lot"]] >= end[b["lot"]]).OnlyEnforceIf([both, order.Not()])

        if enforce_seq_setup:
            for h in H:
                pos = max(1, _int(mm.get((h,), {}).get("pos_h"), 2))
                for l in range(1, pos + 1):
                    for ai in range(len(group)):
                        for bi in range(ai + 1, len(group)):
                            a, b = group[ai], group[bi]
                            for ka in K:
                                va = opts.get((a["lot"], ka, h, l))
                                if not va:
                                    continue
                                for kb in K:
                                    vb = opts.get((b["lot"], kb, h, l))
                                    if not vb:
                                        continue
                                    s_ab = int(round(_num(seq.get((a["product"], b["product"], kb, h), {}).get("s_ij_kh_min"), 0.0)))
                                    s_ba = int(round(_num(seq.get((b["product"], a["product"], ka, h), {}).get("s_ij_kh_min"), 0.0)))
                                    if s_ab == 0 and s_ba == 0:
                                        continue
                                    z_ab = model.NewBoolVar(f"z_{h}_{l}_{ai}_{bi}_{ka}_{kb}")
                                    z_ba = model.NewBoolVar(f"z_{h}_{l}_{bi}_{ai}_{kb}_{ka}")
                                    model.Add(z_ab + z_ba <= 1)
                                    model.Add(z_ab <= va[0])
                                    model.Add(z_ab <= vb[0])
                                    model.Add(z_ba <= va[0])
                                    model.Add(z_ba <= vb[0])
                                    model.Add(start[b["lot"]] >= end[a["lot"]] + s_ab - big_M * (1 - z_ab))
                                    model.Add(start[a["lot"]] >= end[b["lot"]] + s_ba - big_M * (1 - z_ba))
                                    if s_ab > 0:
                                        setup_terms.append(s_ab * z_ab)
                                    if s_ba > 0:
                                        setup_terms.append(s_ba * z_ba)

        week_products = defaultdict(list)
        for b in group:
            week_products[b["product"]].append(b)
        U = {}
        for p, p_lots in week_products.items():
            target = sum(_int(r["production"], 0) for r in stage1_rows if r["week"] == t and r["product"] == p)
            U[p] = model.NewIntVar(0, max(target, 0), f"U_{p}_{t}")
            model.Add(sum(qvar[b["lot"]] for b in p_lots) + U[p] == target)

        cmax = model.NewIntVar(0, limit, "cmax")
        model.AddMaxEquality(cmax, end_vars if end_vars else [model.NewConstant(0)])

        total_U = sum(U.values()) if U else 0
        total_setup = sum(setup_terms) if setup_terms else 0
        model.Minimize(
            int(round(M_U)) * total_U
            + int(round(max(lam, 1.0) * 100)) * cmax
            + int(round(max(mu, 1.0))) * total_setup
        )

        solver = cp_model.CpSolver()
        solver.parameters.max_time_in_seconds = float(time_limit)
        solver.parameters.num_search_workers = 8
        t0 = time.time()
        status = solver.Solve(model)
        wall = round(time.time() - t0, 2)
        st_name = solver.StatusName(status)
        week_status[t] = st_name

        if status not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
            diagnostics.append(dict(
                week=t,
                status=st_name,
                wall_s=wall,
                n_lots=len(group),
                n_options=len(opts),
                allow_drop_lots=allow_drop_lots,
                enforce_pair_compat=enforce_pair_compat,
                enforce_seq_setup=enforce_seq_setup,
                horizon_scale=horizon_scale,
            ))
            for p in week_products:
                target = sum(_int(r["production"], 0) for r in stage1_rows if r["week"] == t and r["product"] == p)
                if target > 0:
                    shortfalls.append(dict(product=p, week=t, missing_qty=target))
            continue

        for b in group:
            lot = b["lot"]
            if solver.Value(active_lot[lot]) != 1:
                continue
            for (l_name, k, h, l), (v, dur, _) in opts.items():
                if l_name == lot and solver.Value(v) == 1:
                    s_val = solver.Value(start[lot])
                    e_val = solver.Value(end[lot])
                    d_val = solver.Value(dur)
                    q_val = solver.Value(qvar[lot])
                    slots_active = max(0, math.ceil((e_val - s_val) / slot_min))
                    all_rows.append(dict(
                        week=t,
                        lot=lot,
                        product=b["product"],
                        quantity=q_val,
                        mold=k,
                        machine=h,
                        position=l,
                        start_min=s_val,
                        end_min=e_val,
                        duration=d_val,
                        w_slots=slots_active,
                    ))
                    break

        for p, uv in U.items():
            val = solver.Value(uv)
            u_values.append(dict(product=p, week=t, shortage=val))
            if val > 0:
                shortfalls.append(dict(product=p, week=t, missing_qty=val))

    return {
        "status": week_status,
        "rows": all_rows,
        "shortfalls": shortfalls,
        "all_scheduled": len(shortfalls) == 0,
        "u_values": u_values,
        "diagnostics": diagnostics,
        "mode": f"drop={allow_drop_lots},pair={enforce_pair_compat},seq={enforce_seq_setup},h={horizon_scale}",
    }


def solve(data, stage1_seconds=45, stage2_seconds=20, max_feedback=3):
    cuts = {}
    history = []
    plan, sched = None, None
    allow_mat_shortage = False
    relax_terminal = False

    for attempt in range(max_feedback + 2):
        plan = stage1(
            data,
            stage1_seconds,
            cuts=cuts,
            allow_mat_shortage=allow_mat_shortage,
            relax_terminal=relax_terminal,
        )
        if plan["status"] == "INFEASIBLE":
            if not allow_mat_shortage:
                allow_mat_shortage = True
                cuts.clear()
                history.append(dict(
                    iteration=attempt,
                    plan_status="RELAX_MATERIAL",
                    schedule_status="PENDING",
                    all_scheduled=False,
                    total_shortage=0,
                    mode="MAT-02 / malzeme açığı serbest bırakıldı",
                ))
                continue
            if not relax_terminal:
                relax_terminal = True
                cuts.clear()
                history.append(dict(
                    iteration=attempt,
                    plan_status="RELAX_TERMINAL",
                    schedule_status="PENDING",
                    all_scheduled=False,
                    total_shortage=0,
                    mode="Terminal/emniyet sınırları gevşetildi",
                ))
                continue

        configs = [
            (False, True, True, True, 1.0),
            (False, False, True, True, 1.0),
            (False, False, False, True, 1.0),
            (True, True, True, False, 1.0),
            (True, False, False, False, 1.25),
        ]
        sched = None
        for cfg in configs:
            cand = stage2(data, plan["rows"], max(10, stage2_seconds), *cfg)
            sched = cand
            if not any("INFEASIBLE" in str(v) for v in cand["status"].values()):
                break

        total_u = sum(u["shortage"] for u in sched.get("u_values", []))
        history.append(dict(
            iteration=attempt,
            plan_status=plan["status"],
            schedule_status=str(sched["status"]),
            all_scheduled=sched["all_scheduled"],
            total_shortage=total_u,
            mode=sched.get("mode", ""),
        ))

        if sched["all_scheduled"]:
            break

        changed = False
        for miss in sched["shortfalls"]:
            key = (miss["product"], miss["week"])
            cur = next((r["production"] for r in plan["rows"] if (r["product"], r["week"]) == key), 0)
            if cur <= 0:
                continue
            delta = miss["missing_qty"] if miss["missing_qty"] > 0 else max(1, math.ceil(cur * 0.2))
            new_val = max(0, cur - delta)
            if new_val < cur and new_val < cuts.get(key, 10**9):
                cuts[key] = new_val
                changed = True
        if not changed:
            break

    return {"plan": plan, "schedule": sched, "feedback": history}
