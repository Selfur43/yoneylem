"""6.4 İki Aşamalı Üretim Planlama ve Çizelgeleme Modeli (Denklem 1-20 uyumlu)."""
from collections import defaultdict
import io
import math
import time
from fractions import Fraction
from math import lcm
import openpyxl
from ortools.linear_solver.python import pywraplp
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


def _eq2_exact_coefficients(values):
    """Exact positive common scaling of Word Eq (2) decimal coefficients."""
    names = ("M_U", "lambda", "mu")
    fractions = []
    for name in names:
        if name not in values or values[name] is None or str(values[name]).strip() == "":
            raise ValueError(f"OBJECTIVE_WEIGHTS: '{name}' parametresi eksik. parameter={name}, value=<Word katsayisi> satiri ekleyin.")
        try:
            v = Fraction(str(values[name]).strip())
        except (ValueError, ZeroDivisionError, OverflowError) as exc:
            raise ValueError(f"OBJECTIVE_WEIGHTS: {name}={values[name]!r} gecerli sayi degil.") from exc
        if v < 0:
            raise ValueError(f"OBJECTIVE_WEIGHTS: {name} negatif olamaz: {values[name]!r}")
        fractions.append(v)
    scale = lcm(*(f.denominator for f in fractions))
    coefficients = tuple(int(f * scale) for f in fractions)
    if max(coefficients) > 2**62:
        raise ValueError("Denklem (2): tam olcekli katsayilar CP-SAT int64 sinirina yakin. Excel katsayilarini kontrol edin.")
    return coefficients, scale


def _validate_eq2_weights(wb):
    rows = _read_sheet(wb, "OBJECTIVE_WEIGHTS")
    if rows is None:
        raise ValueError("OBJECTIVE_WEIGHTS sayfasi eksik/bos. parameter,value sutunlari ve M_U,lambda,mu satirlari gerekli.")
    values = {}
    for n, row in enumerate(rows, 2):
        name = str(row.get("parameter") or "").strip()
        if name in ("M_U", "lambda", "mu"):
            if name in values:
                raise ValueError(f"OBJECTIVE_WEIGHTS: {name} yineleniyor (Excel satiri {n}).")
            values[name] = row.get("value")
    return _eq2_exact_coefficients(values)


def _validate_excel_contract(wb):
    """Fail closed: report exact Excel sheet, row, key and required columns."""
    specs = {
        "RESOURCE_PRODUCT": ("resource", "product", "a_ir_min_per_unit", "sigma_ir_min_setup", "f_ir_setup_cost"),
        "RESOURCE_WEEK": ("resource", "week", "C_rt_min", "OTmax_rt_min", "o_rt_cost_per_min"),
        "MATERIAL_MASTER": ("component", "S_c0_units", "min_terminal_units"),
        "MATERIAL_RECEIPTS": ("component", "week", "R_ct_units"),
        "BOM_FULL": ("component", "product", "b_ci_units_per_product"),
        "MOLD_PRODUCT": ("product", "mold", "g_ik_binary"),
        "MOLD_MACHINE": ("mold", "machine", "c_kh_binary"),
        "MOLD_MASTER": ("mold", "nm_k_units", "min_lot_units", "max_lot_units"),
        "MACHINE_MASTER": ("machine", "pos_h"),
        "CURE_TIME": ("product", "machine", "tau_ih_min_per_unit"),
        "MOLD_PAIR_COMPAT": ("mold_1", "mold_2", "machine", "v_kkh_binary"),
        "SEQ_SETUP": ("product_from", "product_to", "mold", "machine", "s_ij_kh_min"),
        "DEMAND_STOCK": ("product", "week", "d_it_units", "I0_units", "B0_units", "SS_it_units", "M_it_units", "terminal_max_units"),
    }
    keycols = {"RESOURCE_PRODUCT":2,"RESOURCE_WEEK":2,"MATERIAL_MASTER":1,"MATERIAL_RECEIPTS":2,"BOM_FULL":2,"MOLD_PRODUCT":2,"MOLD_MACHINE":2,"MOLD_MASTER":1,"MACHINE_MASTER":1,"CURE_TIME":2,"MOLD_PAIR_COMPAT":3,"SEQ_SETUP":4,"DEMAND_STOCK":2}
    issues=[]; records={}
    for sheet, columns in specs.items():
        if sheet not in wb.sheetnames:
            issues.append(f"[{sheet}] SAYFA YOK. Excel'e '{sheet}' sayfasini ekleyin; sutunlar: {', '.join(columns)}")
            continue
        ws=wb[sheet]; heads={str(c.value).strip():c.column for c in ws[1] if c.value is not None}
        missing=[c for c in columns if c not in heads]
        if missing:
            issues.append(f"[{sheet}!1] EKSIK SUTUN: {', '.join(missing)}. Basliklari tam bu isimlerle ekleyin.")
            continue
        rec={}; nk=keycols[sheet]
        for row in range(2,ws.max_row+1):
            vals={c:ws.cell(row,heads[c]).value for c in columns}
            if all(v is None or str(v).strip()=='' for v in vals.values()): continue
            key=tuple(str(vals[c]).strip() if vals[c] is not None else '' for c in columns[:nk])
            if any(not v for v in key):
                issues.append(f"[{sheet}!{row}] ANAHTAR EKSIK: {columns[:nk]} doldurulmali.");continue
            if key in rec: issues.append(f"[{sheet}!{row}] TEKRAR EDEN ANAHTAR {key}; ilk satir {rec[key][0]}.")
            rec[key]=(row,vals)
            for c in columns[nk:]:
                v=vals[c]
                # Terminal upper bound is required for H4 only, not every week.
                if sheet=='DEMAND_STOCK' and c=='terminal_max_units' and key[1]!='H4': continue
                if v is None or str(v).strip()=='':
                    issues.append(f"[{sheet}!{row}, {c}] EKSIK DEGER: {key}. {c} alanini Excel'e girin; otomatik varsayilan kullanilmaz.")
                elif c not in ('product','week','component','mold','machine','resource','mold_1','mold_2','product_from','product_to'):
                    try:
                        f=float(v)
                        if not math.isfinite(f): raise ValueError()
                        if c.endswith('_binary') and f not in (0,1): raise ValueError()
                        if c in ('nm_k_units','pos_h','min_lot_units','max_lot_units') and f<=0: raise ValueError()
                        if c=='tau_ih_min_per_unit' and f<=0: raise ValueError()
                        if c not in ('I0_units','B0_units') and f<0: raise ValueError()
                    except (TypeError,ValueError): issues.append(f"[{sheet}!{row}, {c}] GECERSIZ DEGER {v!r}: {key}; gecerli sayisal deger girin.")
        records[sheet]=rec
    if issues: raise ValueError('EXCEL VERI SOZLESMESI HATALARI (ilk 35):\n'+'\n'.join(issues[:35])+ (f'\n... ve {len(issues)-35} ek hata' if len(issues)>35 else ''))
    ds=records['DEMAND_STOCK']; products=sorted({k[0] for k in ds}); weeks=sorted({k[1] for k in ds}); components=sorted({k[0] for k in records['MATERIAL_MASTER']}); molds=sorted({k[0] for k in records['MOLD_MASTER']}); machines=sorted({k[0] for k in records['MACHINE_MASTER']}); resources=sorted({k[0] for k in records['RESOURCE_WEEK']})
    required={
        'RESOURCE_WEEK':[(r,t) for r in resources for t in weeks],
        'RESOURCE_PRODUCT':[(r,p) for r in resources for p in products],
        'MATERIAL_RECEIPTS':[(c,t) for c in components for t in weeks],
        'BOM_FULL':[(c,p) for c in components for p in products],
        'MOLD_PRODUCT':[(p,k) for p in products for k in molds],
        'MOLD_MACHINE':[(k,h) for k in molds for h in machines],
        'CURE_TIME':[(p,h) for p in products for h in machines],
        'MOLD_PAIR_COMPAT':[(k1,k2,h) for h in machines for k1 in molds for k2 in molds if k1!=k2],
        'SEQ_SETUP':[(p1,p2,k,h) for p1 in products for p2 in products for k in molds for h in machines],
        'DEMAND_STOCK':[(p,t) for p in products for t in weeks],
    }
    for sheet,keys in required.items():
        for key in keys:
            if key not in records[sheet]: issues.append(f"[{sheet}] EKSIK KAYIT {key}. Bu anahtarlarla yeni satir ekleyin; {', '.join(specs[sheet])} sutunlarini doldurun.")
    for (p,t),(row,vals) in ds.items():
        if t=='H4' and float(vals['terminal_max_units']) < float(vals['SS_it_units']):
            issues.append(f"[DEMAND_STOCK!{row}] {p}/H4: terminal_max_units={vals['terminal_max_units']} < SS_it_units={vals['SS_it_units']}; terminal ust siniri emniyet stokundan kucuk olamaz.")
    for (k,),(row,vals) in records['MOLD_MASTER'].items():
        if float(vals['min_lot_units'])>float(vals['max_lot_units']): issues.append(f"[MOLD_MASTER!{row}] {k}: min_lot_units max_lot_units degerini asiyor.")
    for (k1,k2,h),(row,vals) in records['MOLD_PAIR_COMPAT'].items():
        reverse=records['MOLD_PAIR_COMPAT'].get((k2,k1,h))
        if reverse and vals['v_kkh_binary']!=reverse[1]['v_kkh_binary']:
            issues.append(f"[MOLD_PAIR_COMPAT!{row}] {k1}/{k2}/{h}: ters yon satiri {reverse[0]} ile uyumsuz; iki yonu ayni 0/1 yapin.")
    if issues: raise ValueError('EXCEL KAPSAM VE TUTARLILIK HATALARI (ilk 35):\n'+'\n'.join(issues[:35])+(f'\n... ve {len(issues)-35} ek hata' if len(issues)>35 else ''))

def read_data(source):
    wb = _open_workbook_safe(source)
    _validate_excel_contract(wb)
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
                pass  # Undefined compatibility is NOT assumed to be 1.
    for pf in products:
        for pt in products:
            for k in molds:
                for h in machines:
                    pass  # Missing setup values must be supplied explicitly
    for p in products:
        for h in machines:
            pass  # Missing cure times must be supplied explicitly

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

    _validate_eq2_weights(wb)  # Denklem (2): eksik katsayiyi varsayma.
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
                M_it_units=d.get("M_it_units", 0),
                min_batch_units=10,
                terminal_min_units=0,
                terminal_max_units=None,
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
                    "terminal_min_units", "terminal_max_units", "terminal_backlog_max_units",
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
    initial_setup_sheet = _read_sheet(wb, "LOT_INITIAL_SETUP") or []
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
        "LOT_INITIAL_SETUP": initial_setup_sheet,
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


def stage1(data, time_limit=45, cuts=None, allow_mat_shortage=False, relax_terminal=False, no_good_plans=None):
    if relax_terminal:
        raise ValueError("Word Denklem (9) terminal kosullari gevsetilemez.")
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
            cap_x = _int(d.get("M_it_units"), 0)
            if cap_x < 0: raise ValueError(f"Negatif M_it: {p}, {t}")
            x[p, t] = solver.IntVar(0, cap_x, f"x_{p}_{t}")
            I[p, t] = solver.IntVar(0, INF, f"I_{p}_{t}")
            B[p, t] = solver.IntVar(0, INF, f"B_{p}_{t}")
            y[p, t] = solver.BoolVar(f"y_{p}_{t}")
            solver.Add(x[p, t] <= cap_x * y[p, t])
            min_b = _num(d.get("min_batch_units"), 0)
            if cuts and (p, t) in cuts:
                cut_val = max(0, _int(cuts[p, t], cap_x))
                solver.Add(x[p, t] <= cut_val)
                
            solver.Add(x[p, t] >= min_b * y[p, t])

            prevI = I[p, T[ti - 1]] if ti > 0 else _num(d.get("I0_units"), 0)
            prevB = B[p, T[ti - 1]] if ti > 0 else _num(d.get("B0_units"), 0)
            solver.Add(I[p, t] - B[p, t] == prevI - prevB + x[p, t] - _num(d.get("d_it_units"), 0))
            if not relax_terminal:
                solver.Add(I[p, t] >= _num(d.get("SS_it_units"), 0))

            if ti == len(T) - 1 and not relax_terminal:
                # Word Eq. (9): I_iT <= I_i^term, never a lower terminal bound.
                raw_max = d.get("terminal_max_units")
                if raw_max is None or str(raw_max).strip() == "":
                    raise ValueError(
                        f"Denklem (9): DEMAND_STOCK sayfasinda {p}/{t} icin "
                        "terminal_max_units (I_i^term) zorunludur. "
                        "terminal_min_units ust sinir yerine kullanilamaz."
                    )
                terminal_max = _num(raw_max, -1)
                if not math.isfinite(terminal_max) or terminal_max < 0 or terminal_max != int(terminal_max):
                    raise ValueError(f"Gecersiz terminal_max_units: {p}/{t}: {raw_max}")
                solver.Add(I[p, t] <= terminal_max)
                t_bmax = _num(d.get("terminal_backlog_max_units"), 10**6)
                if t_bmax < 10**6:
                    solver.Add(B[p, t] <= t_bmax)

    # Exact combinatorial Benders feasibility cuts. Exclude ONLY a complete
    # integer master assignment proved infeasible by CP-SAT. No heuristic caps.
    for cut_id, excluded in enumerate(no_good_plans or []):
        expected = {(p,t) for p in P for t in T}
        if set(excluded) != expected:
            raise ValueError(f"Geri besleme kesmesi {cut_id}: tam x_it vektoru gerekli")
        deviations = []
        for p,t in sorted(expected):
            value = int(excluded[p,t]); ub = _int(D[p,t].get("M_it_units"), 0)
            if not 0 <= value <= ub:
                raise ValueError(f"Gecersiz no-good kesmesi {cut_id}: {p}/{t}={value}, M_it={ub}")
            if value > 0:
                lower = solver.BoolVar(f"nogood_lower_{cut_id}_{p}_{t}")
                solver.Add(x[p,t] <= value - 1 + (ub - value + 1) * (1 - lower))
                deviations.append(lower)
            if value < ub:
                higher = solver.BoolVar(f"nogood_higher_{cut_id}_{p}_{t}")
                solver.Add(x[p,t] >= value + 1 - (value + 1) * (1 - higher))
                deviations.append(higher)
        if not deviations:
            raise ValueError("Geri besleme: tek olasi plan CP-SAT tarafindan uygulanamaz bulundu")
        solver.Add(solver.Sum(deviations) >= 1)
    for p in P:
        origins = [-1] + list(range(len(T)))
        d0 = D.get((p, T[0]), {})
        if _int(d0.get("B0_units"), 0) != 0:
            raise ValueError(f"Denklem (1): {p} icin B0>0; baslangic gecikmelerinin yas dagilimi verilmeden L_itd kesin hesaplanamaz.")
        for ti, t in enumerate(T):
            active = [o for o in origins if o <= ti]
            for o in active:
                original = _int(d0.get("B0_units"), 0) if o == -1 else _int(D.get((p, T[o]), {}).get("d_it_units"), 0)
                cohort[p, o, ti] = solver.NumVar(0, max(original, 0), f"L_{p}_{o}_{t}")
                served[p, o, ti] = solver.NumVar(0, max(original, 0), f"F_{p}_{o}_{t}")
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

    # Word Eq. (1): L_itd is the amount overdue for AT LEAST d periods,
    # not the outstanding amount of a single order-origin cohort.
    # Eq. (4) priority is implemented as three exact lexicographic solves:
    # weighted backlog, cumulative age penalty, then ordinary costs.
    M_B = _num(W.get("M_B"), 100000.0)
    M_L = _num(W.get("M_L"), 1000.0)
    if not (math.isfinite(M_B) and math.isfinite(M_L) and M_B > M_L > 0):
        raise ValueError("Denklem (4): M_B > M_L > 0 gereklidir.")
    backlog_terms, age_terms, cost_terms = [], [], []
    for p in P:
        for ti, t in enumerate(T):
            row = D[p, t]
            priority = _num(row.get("priority_Pi"), 1.0)
            if priority <= 0:
                raise ValueError(f"Gecersiz P_i: {p}/{t}")
            backlog_terms.append(priority * B[p, t])
            for age in range(1, ti + 2):
                pi_row = AGE.get((p, age))
                if pi_row is None:
                    raise ValueError(f"BACKLOG_AGE eksik: {p}, yas={age}")
                pi = _num(pi_row.get("pi_id_cost_per_unit"), -1)
                if pi < 0 or not math.isfinite(pi):
                    raise ValueError(f"Gecersiz pi_id: {p}, yas={age}")
                # An order from origin o is at least 'age' periods late iff
                # ti - o + 1 >= age. B0=0 was required above.
                eligible = [o for o in range(ti + 1) if ti - o + 1 >= age]
                if eligible:
                    age_terms.append(priority * pi * solver.Sum(cohort[p, o, ti] for o in eligible))
            cost_terms.extend([
                _num(row.get("unit_production_cost"), 0) * x[p, t],
                _num(row.get("unit_holding_cost"), 0) * I[p, t],
                solver.Sum(_num(A.get((r, p), {}).get("f_ir_setup_cost"), 0) * y[p, t] for r in R),
            ])
    for (r, t), var in ot.items():
        cost_terms.append(_num(CAP[r, t].get("o_rt_cost_per_min"), 0) * var)
    backlog_expr = solver.Sum(backlog_terms)
    age_expr = solver.Sum(age_terms)
    cost_expr = solver.Sum(cost_terms)
    # Word Eq(1): solve the SINGLE finite weighted objective, not three passes.
    weighted_expr = M_B * backlog_expr + M_L * age_expr + cost_expr
    solver.Minimize(weighted_expr)
    status = solver.Solve()
    label = {solver.OPTIMAL:"OPTIMAL", solver.FEASIBLE:"FEASIBLE",
             solver.INFEASIBLE:"INFEASIBLE",solver.UNBOUNDED:"UNBOUNDED"}.get(status,str(status))
    if status not in (solver.OPTIMAL,solver.FEASIBLE):
        return {"status":label,"rows":[],"material":[],"material_shortage":[],
                "capacity":[],"backlog_cohorts":[],"weighted_objective_proven":False,
                "priority_proven":False}
    objective_passes = [{"priority":"WORD_WEIGHTED_EQ1","status":label,
                         "value":solver.Objective().Value()}]
    # Eq(4) M_B > M_L > 0 is verified. Strict lexicographic dominance is
    # NOT inferred from this inequality without certified finite bounds.
    priority_check = {"M_B":M_B,"M_L":M_L,"ordering_verified":True,
                      "lexicographic_dominance_proven":False,
                      "reason":"M_B>M_L>0 alone does not prove dominance over age and cost ranges."}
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
        "weighted_objective_proven": status == solver.OPTIMAL,
        "priority_coefficient_check": priority_check,
        "objective_priority_passes": objective_passes,
        "priority_proven": False,  # strict hierarchy is not certified by finite weights
        "rows": rows,
        "material": material,
        "material_shortage": material_shortage,
        "capacity": capacity,
        "backlog_cohorts": cohorts_out,
        "backlog_age_cumulative": [dict(product=p, week=t, age=age, outstanding_at_least_age=sum(round(cohort[p, o, ti].solution_value()) for o in range(ti+1) if ti-o+1 >= age)) for p in P for ti,t in enumerate(T) for age in range(1,ti+2)],
        "relaxed_material": allow_mat_shortage,
        "relaxed_terminal": relax_terminal,
    }


def build_lots(stage1_rows, data):
    """Word B_it is an INPUT set, never derived by splitting MPS quantities.

    LOTS must define one unique lot per row: lot, product, week.
    Lot quantity is NOT read from Excel; q_b is optimized in stage2.
    """
    source = data.get("LOTS") or []
    if not source:
        raise ValueError("Denklem (11)-(12): LOTS sayfasi bos/eksik. "
                         "'lot', 'product', 'week' sutunlariyla Word B_it lot kumesini girin. "
                         "Lot sayisi MPS miktarindan tahmin edilemez.")
    targets={(str(r['product']),str(r['week'])):int(r['production']) for r in stage1_rows}
    lots=[]; seen=set(); coverage=defaultdict(int)
    for excel_row, raw in enumerate(source,start=2):
        lot=str(raw.get('lot') or '').strip()
        p=str(raw.get('product') or '').strip()
        t=str(raw.get('week') or '').strip()
        if not all((lot,p,t)):
            raise ValueError(f"LOTS!{excel_row}: lot, product, week alanlari zorunlu.")
        if lot in seen:
            raise ValueError(f"LOTS!{excel_row}: tekrarlanan lot kimligi {lot!r}.")
        if (p,t) not in targets:
            raise ValueError(f"LOTS!{excel_row}: {p}/{t} icin MPS kaydi yok.")
        if targets[p,t]<=0:
            raise ValueError(f"LOTS!{excel_row}: {p}/{t} MPS=0; Word tek atama "
                             "kosulu altinda pozitif lot tanimlanamaz.")
        seen.add(lot);coverage[p,t]+=1
        lots.append(dict(lot=lot,product=p,week=t,qty=None))
    for key,target in targets.items():
        if target>0 and coverage[key]==0:
            raise ValueError(f"LOTS: {key[0]}/{key[1]} icin MPS={target}, "
                             "ancak hic lot tanimlanmamis. LOTS sayfasina lot ekleyin.")
        if target>0 and coverage[key]>target:
            raise ValueError(f"LOTS: {key[0]}/{key[1]} icin {coverage[key]} lot "
                             f"ama hedef yalniz {target} adet; her lot en az 1 adet olmali.")
    # Necessary aggregate quantity bounds for the fixed Word B_it set.
    # They are NOT a proof of full schedule feasibility (time and mold conflicts
    # are checked by the CP-SAT subproblem).
    mp = keyed(data, "MOLD_PRODUCT", "product", "mold")
    mh = keyed(data, "MOLD_MACHINE", "mold", "machine")
    mold = keyed(data, "MOLD_MASTER", "mold")
    machines = data["_sets"]["H"]
    for (p,t), n in sorted(coverage.items()):
        target = targets[p,t]
        capacities=[]
        for k in data["_sets"]["K"]:
            if mp.get((p,k),{}).get("g_ik_binary") != 1:
                continue
            if not any(mh.get((k,h),{}).get("c_kh_binary") == 1 for h in machines):
                continue
            r=mold.get((k,))
            if r is None:
                raise ValueError(f"MOLD_MASTER: {k} kaydi eksik")
            lo=int(r["min_lot_units"]);hi=int(r["max_lot_units"])
            if lo<1 or hi<lo:
                raise ValueError(f"MOLD_MASTER: {k} icin min_lot_units/max_lot_units gecersiz")
            capacities.append((lo,hi))
        if not capacities:
            raise ValueError(f"LOTS: {p}/{t} icin uygun kalip-makine yok; MOLD_PRODUCT, MOLD_MACHINE kontrol edin")
        lower=n*min(x[0] for x in capacities)
        upper=n*max(x[1] for x in capacities)
        if lower>target:
            raise ValueError(f"LOTS: {p}/{t} icin {n} lotun zorunlu asgari miktari en az {lower} adet, MPS={target}. "
                             "LOTS satir sayisini veya MOLD_MASTER.min_lot_units degerlerini gercek fiziksel veriye gore duzeltin; otomatik lot iptali yok.")
        # U>=0 permits partial target coverage. Thus upper < target is not
        # infeasibility; it is a certified lower bound on unmet quantity.
    return lots

def _exact_integer_minute(value, source):
    """Fail closed: integer-minute formulation is not exact for fractional durations."""
    try:
        v = float(value)
    except (ValueError, TypeError):
        raise ValueError(f"Denklem (14): {source} sayisal degil: {value!r}.")
    if not math.isfinite(v) or v < 0 or not v.is_integer():
        raise ValueError(
            f"Denklem (14) surekli/tamsayi dakika esdegerligi KANITLANAMADI: "
            f"{source}={value!r} dakika. Mevcut CP-SAT dakika izgara modeli "
            "kesirli sureyi yuvarlayamaz. Excel'deki gercek degeri degistirmeyin; "
            "kesirli zamani tam temsil eden rasyonel zaman olcegi veya surekli-zaman "
            "modeli gereklidir. Cozum durduruldu."
        )
    return int(v)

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
    if allow_drop_lots:
        raise ValueError("Word Denklem (12): lot iptali yasak; allow_drop_lots=True kullanilamaz.")
    if not enforce_seq_setup:
        raise ValueError("Denklem (16) ardısik hazirlik kisitlari kapatilamaz.")
    if not enforce_pair_compat:
        raise ValueError("Denklem (19): enforce_pair_compat=False kullanilamaz.")
    if not enforce_lot_bounds:
        raise ValueError("Word lot miktari kapasite kosullari kapatilamaz: enforce_lot_bounds=False")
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
    # eta_bkhl is an independent initial setup parameter, NOT a same-product transition.
    eta_rows = data.get("LOT_INITIAL_SETUP") or []
    if not eta_rows:
        raise ValueError("LOT_INITIAL_SETUP sayfasi eksik/bos: lot,mold,machine,position,eta_min sutunlarini ekleyin.")
    initial_eta = {}
    for excel_row, r in enumerate(eta_rows, 2):
        try:
            key = (str(r["lot"]).strip(),str(r["mold"]).strip(),str(r["machine"]).strip(),int(r["position"]))
            if not all(key[:3]) or key in initial_eta:
                raise ValueError("bos veya tekrar eden anahtar")
            initial_eta[key] = _exact_integer_minute(r["eta_min"],f"LOT_INITIAL_SETUP!{excel_row}.eta_min")
        except (KeyError,ValueError,TypeError) as exc:
            raise ValueError(f"LOT_INITIAL_SETUP!{excel_row}: lot,mold,machine,position,eta_min kaydini duzeltin: {exc}") from exc
    W = {r["parameter"]: r["value"] for r in data["OBJECTIVE_WEIGHTS"]}

    (eq2_MU, eq2_lambda, eq2_mu), eq2_scale = _eq2_exact_coefficients(W)

    all_rows, week_status, shortfalls, u_values, diagnostics = [], {}, [], [], []
    objective_rows = []
    transition_rows = []
    mold_occupancy_rows, mold_audit_rows = [], []
    time_audit_rows = []

    for t in T:
        group = [b for b in lots if b["week"] == t]
        if not group:
            week_status[t] = "EMPTY"
            continue

        h_info = hor.get((t,), {"horizon_min": 6000, "slot_min": 60, "big_M_time_min": 12000})
        limit = _exact_integer_minute(_num(h_info.get("horizon_min"), 6000) * horizon_scale, f"SCHEDULE_HORIZON[{t}].horizon_min")
        slot_min = max(1, int(_num(h_info.get("slot_min"), 60)))
        big_M = max(limit * 2, int(_num(h_info.get("big_M_time_min"), 12000)))

        model = cp_model.CpModel()
        opts, start, end, qvar, active_lot = {}, {}, {}, {}, {}
        first_by_resource = {}
        eta_option = {}
        intervals = defaultdict(list)
        mold_intervals = defaultdict(list)
        setup_terms = []
        end_vars = []

        for b in group:
            name = b["lot"]
            start[name] = model.NewIntVar(0, limit, f"st_{name}")
            end[name] = model.NewIntVar(0, limit, f"ct_{name}")
            # Word (12): every generated lot must be assigned exactly once.
            # No cancellation / optional active lot decision is allowed.
            active_lot[name] = model.NewConstant(1)

            compat_molds = [k for k in K if mp.get((b["product"], k), {}).get("g_ik_binary") == 1]
            if not compat_molds:
                raise ValueError(f"Ürün için uyumlu kalıp yok: {b['product']}")
            target = next(int(r["production"]) for r in stage1_rows
                            if r["product"] == b["product"] and r["week"] == t)
            qvar[name] = model.NewIntVar(1, target, f"q_{name}")

            cand = []
            for k in compat_molds:
                nm_k = max(1, _int(mold[(k,)].get("nm_k_units"), 1))
                for h in H:
                    if mh.get((k, h), {}).get("c_kh_binary") != 1:
                        continue
                    pos = max(1, _int(mm.get((h,), {}).get("pos_h"), 2))
                    tau = _num(ct.get((b["product"], h), {}).get("tau_ih_min_per_unit"), 0)
                    if tau <= 0:
                        raise ValueError(f"CURE_TIME eksik veya gecersiz: {b['product']}, {h}")
                    tau = _exact_integer_minute(tau, f"CURE_TIME[{b['product']},{h}].tau_ih_min_per_unit")
                    for l in range(1, pos + 1):
                        v = model.NewBoolVar(f"a_{name}_{k}_{h}_{l}")
                        eta_key = (name,k,h,l)
                        if eta_key not in initial_eta:
                            raise ValueError(f"LOT_INITIAL_SETUP: {eta_key} icin eta_min eksik. Bu anahtarla satir ekleyin.")
                        eta_val = initial_eta[eta_key]
                        first_key = (h,l,name)
                        if first_key not in first_by_resource:
                            first_by_resource[first_key] = model.NewBoolVar(f"first_{t}_{h}_{l}_{name}")
                        first_option = model.NewBoolVar(f"first_option_{name}_{k}_{h}_{l}")
                        model.Add(first_option <= v)
                        model.Add(first_option <= first_by_resource[first_key])
                        model.Add(first_option >= v + first_by_resource[first_key] - 1)
                        eta_option[eta_key] = (eta_val,first_option)

                        if enforce_lot_bounds:
                            q_min_kl = _int(mold[(k,)].get("min_lot_units"), 10)
                            q_max_kl = _int(mold[(k,)].get("max_lot_units"), 110)
                            model.Add(qvar[name] >= q_min_kl).OnlyEnforceIf(v)
                            model.Add(qvar[name] <= q_max_kl).OnlyEnforceIf(v)

                        dur = model.NewIntVar(0, limit, f"dur_{name}_{k}_{h}_{l}")
                        model.Add(dur == tau * qvar[name] + eta_val * first_option).OnlyEnforceIf(v)

                        iv = model.NewOptionalIntervalVar(start[name], dur, end[name], v, f"iv_{name}_{k}_{h}_{l}")
                        opts[name, k, h, l] = (v, dur, iv)
                        cand.append(v)
                        intervals[t, h, l].append(iv)
                        mold_intervals[(t, k, nm_k)].append(iv)

            if not cand:
                raise ValueError(f"Denklem (12): {name} lotu icin uygun kalip-makine-pozisyon yok.")
            model.Add(sum(cand) == 1)
            end_vars.append(end[name])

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
                if nm_k == 1:
                    model.AddNoOverlap(arr)
                else:
                    model.AddCumulative(arr, [1] * len(arr), nm_k)

        if enforce_pair_compat:
            for h in H:
                pos = max(1, _int(mm.get((h,), {}).get("pos_h"), 2))
                for ai in range(len(group)):
                    for bi in range(ai + 1, len(group)):
                        a, b = group[ai], group[bi]
                        for ka in K:
                            for kb in K:
                                if ka == kb:
                                    continue
                                direct = pair.get((ka, kb, h))
                                reverse = pair.get((kb, ka, h))
                                if direct is None or reverse is None:
                                    raise ValueError(f"Denklem (19): MOLD_PAIR_COMPAT eksik: {(ka,kb,h)}")
                                v1 = _int(direct.get("v_kkh_binary"), -1)
                                v2 = _int(reverse.get("v_kkh_binary"), -1)
                                if v1 not in (0,1) or v2 not in (0,1) or v1 != v2:
                                    raise ValueError(f"Denklem (19): tutarsiz kalip uyumu: {(ka,kb,h)}")
                                if v1 == 1:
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

        # Eq. (16): z[b,b_prime,h,l] = 1 only for an IMMEDIATE successor.
        # A single directed path is formed on each machine-position resource.
        # Positive processing times rule out directed subtours.
        direct_successors = {}
        if enforce_seq_setup:
            for h in H:
                for l in range(1, max(1, _int(mm.get((h,), {}).get("pos_h"), 2)) + 1):
                    names = [b["lot"] for b in group if any((b["lot"],k,h,l) in opts for k in K)]
                    if not names:
                        continue
                    by_name = {b["lot"]: b for b in group}
                    assigned = {}
                    for name in names:
                        assigned[name] = model.NewBoolVar(f"assigned_{t}_{h}_{l}_{name}")
                        model.Add(assigned[name] == sum(opts[(name,k,h,l)][0] for k in K if (name,k,h,l) in opts))
                    used = model.NewBoolVar(f"used_{t}_{h}_{l}")
                    model.Add(sum(assigned.values()) >= used)
                    model.Add(sum(assigned.values()) <= len(names)*used)
                    starts = {name:first_by_resource[h,l,name] for name in names}
                    finishes = {name:model.NewBoolVar(f"last_{t}_{h}_{l}_{name}") for name in names}
                    model.Add(sum(starts.values()) == used)
                    model.Add(sum(finishes.values()) == used)
                    arcs = {}
                    for a_name in names:
                        for b_name in names:
                            if a_name == b_name:
                                continue
                            z = model.NewBoolVar(f"z_direct_{t}_{h}_{l}_{a_name}_{b_name}")
                            arcs[a_name,b_name] = z
                            model.Add(z <= assigned[a_name])
                            model.Add(z <= assigned[b_name])
                            # Setup depends on the successor mold; charge only actual transitions.
                            bprod = by_name[b_name]["product"]
                            aprod = by_name[a_name]["product"]
                            for k in K:
                                opt = opts.get((b_name,k,h,l))
                                if opt is None:
                                    continue
                                key = (aprod,bprod,k,h)
                                if key not in seq:
                                    raise ValueError(f"Denklem (16): SEQ_SETUP eksik: {key}")
                                setup_raw = _num(seq[key].get("s_ij_kh_min"), -1)
                                if setup_raw < 0:
                                    raise ValueError(f"Denklem (16): negatif veya eksik hazirlik suresi: {key}")
                                setup = _exact_integer_minute(setup_raw, f"SEQ_SETUP{key}")
                                selected = model.NewBoolVar(f"transition_{t}_{h}_{l}_{a_name}_{b_name}_{k}")
                                model.Add(selected <= z)
                                model.Add(selected <= opt[0])
                                model.Add(selected >= z + opt[0] - 1)
                                model.Add(start[b_name] >= end[a_name] + setup).OnlyEnforceIf(selected)
                                if setup:
                                    setup_terms.append(setup * selected)
                                direct_successors[(a_name,b_name,h,l,k)] = (selected,setup)
                    for name in names:
                        model.Add(starts[name] + sum(arcs[a,name] for a in names if (a,name) in arcs) == assigned[name])
                        model.Add(finishes[name] + sum(arcs[name,b] for b in names if (name,b) in arcs) == assigned[name])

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

        # --- Değişiklik 3: tek kalıplı ürünler için geçerli cmax alt sınırı ---
        for p, p_lots in week_products.items():
            compat_molds = [k for k in K if mp.get((p, k), {}).get("g_ik_binary") == 1]
            if len(compat_molds) == 1:
                k_only = compat_molds[0]
                if _int(mold[(k_only,)].get("nm_k_units"), 1) == 1:
                    taus = []
                    for h in H:
                        if mh.get((k_only, h), {}).get("c_kh_binary") == 1:
                            tau_val = _num(ct.get((p, h), {}).get("tau_ih_min_per_unit"), 0)
                            if tau_val > 0:
                                taus.append(_exact_integer_minute(
                                    tau_val, f"CURE_TIME[{p},{h}].tau_ih_min_per_unit"
                                ))
                    if taus:
                        tau_min = min(taus)
                        target_p = sum(_int(r["production"], 0) for r in stage1_rows
                                       if r["week"] == t and r["product"] == p)
                        model.Add(cmax >= tau_min * (target_p - U[p]))

        # --- Değişiklik 4: pozisyon simetrisi kırma ---
        for h in H:
            pos = max(1, _int(mm.get((h,), {}).get("pos_h"), 2))
            if pos >= 2:
                used_pos = []
                for l in range(1, pos + 1):
                    terms = []
                    for b in group:
                        for k in K:
                            opt = opts.get((b["lot"], k, h, l))
                            if opt is not None:
                                terms.append(opt[0])
                    if terms:
                        u = model.NewBoolVar(f"used_pos_{t}_{h}_{l}")
                        model.AddMaxEquality(u, terms)
                        used_pos.append(u)
                for l in range(1, len(used_pos)):
                    model.Add(used_pos[l - 1] >= used_pos[l])

        total_U = sum(U.values()) if U else 0
        total_setup = sum(setup_terms) if setup_terms else 0
        # One common positive multiplier preserves the exact Word (2) objective.
        model.Minimize(
            eq2_MU * total_U
            + eq2_lambda * cmax
            + eq2_mu * total_setup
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
            for (l_name, k, h, l), (v, dur, _) in opts.items():
                if l_name == lot and solver.Value(v) == 1:
                    s_val = solver.Value(start[lot])
                    e_val = solver.Value(end[lot])
                    d_val = solver.Value(dur)
                    q_val = solver.Value(qvar[lot])
                    tau_exact = _exact_integer_minute(ct[(b["product"], h)]["tau_ih_min_per_unit"], f"CURE_TIME[{b['product']},{h}].tau_ih_min_per_unit")
                    eta_exact = initial_eta[lot,k,h,l] if solver.Value(first_by_resource[h,l,lot]) else 0
                    expected_duration = tau_exact * q_val + eta_exact
                    residual = (e_val - s_val) - expected_duration
                    time_audit_rows.append(dict(week=t,lot=lot,product=b["product"],mold=k,machine=h,position=l,
                        quantity=q_val,tau_min_per_unit=tau_exact,eta_min=eta_exact,start_min=s_val,end_min=e_val,
                        lhs_duration_min=e_val-s_val,rhs_duration_min=expected_duration,residual_min=residual,
                        status="PASS" if residual == 0 else "FAIL",time_domain="integer-minute; conditional equivalence"))
                    if residual != 0:
                        raise RuntimeError(f"Denklem (14) ihlali: {lot}: CT-ST={e_val-s_val}, tau*q+eta={expected_duration}")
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
                        initial_setup_min=eta_exact,
                        first_on_position=bool(solver.Value(first_by_resource[h,l,lot])),
                        w_slots=slots_active,
                    ))
                    break

        for (a_name,b_name,h,l,k),(selected,setup) in direct_successors.items():
            if solver.Value(selected):
                transition_rows.append(dict(week=t, machine=h, position=l,
                    predecessor=a_name, successor=b_name, successor_mold=k,
                    setup_min=setup, predecessor_end_min=solver.Value(end[a_name]),
                    successor_start_min=solver.Value(start[b_name]),
                    successor_initial_setup_min=0, predecessor_product=next(b["product"] for b in group if b["lot"]==a_name), successor_product=next(b["product"] for b in group if b["lot"]==b_name), z_direct=1))

        # EQUIVALENCE CERTIFICATE for integer-minute half-open intervals:
        # w[k,h,l,theta] = OR_{b assigned(k,h,l)} (ST_b <= theta < CT_b).
        # AddCumulative is equivalent to Eq17 on every theta because each
        # optional interval has unit demand and the same half-open endpoints.
        # AddNoOverlap is equivalent to Eq18 on each machine-position.
        # For v_kk'h=0, the reified pairwise non-overlap below is equivalent
        # to Eq19 on every theta (for distinct k,k' on the same machine).
        # Proof applies to integer-minute occupancy, not fractional time.
        # Eq (17)-(19): exact minute-indexed w derived from integer start/end.
        # A lot occupies minute theta iff ST <= theta < CT. These are exact
        # occupancy indicators for the integer-minute CP-SAT time domain.
        selected = [x for x in all_rows if x["week"] == t]
        for row in selected:
            mold_occupancy_rows.append(dict(week=t, mold=row["mold"], machine=row["machine"],
                position=row["position"], lot=row["lot"], theta_from=row["start_min"],
                theta_to_exclusive=row["end_min"], w_value=1))
        events = sorted({0, limit} | {v for row in selected for v in (row["start_min"],row["end_min"])})
        violations = []
        for left,right in zip(events,events[1:]):
            if left == right: continue
            active = [x for x in selected if x["start_min"] <= left < x["end_min"]]
            for k in K:
                count = sum(x["mold"] == k for x in active)
                capacity = _int(mold[(k,)].get("nm_k_units"), -1)
                if capacity < 1 or count > capacity:
                    violations.append((17,left,k,count,capacity))
            for h in H:
                for l in range(1,max(1,_int(mm.get((h,),{}).get("pos_h"),2))+1):
                    count = sum(x["machine"]==h and x["position"]==l for x in active)
                    if count > 1: violations.append((18,left,h,l,count))
                hrows = [x for x in active if x["machine"]==h]
                for ai in range(len(hrows)):
                    for bi in range(ai+1,len(hrows)):
                        ka,kb = hrows[ai]["mold"],hrows[bi]["mold"]
                        if ka == kb: continue
                        entry = pair.get((ka,kb,h))
                        if entry is None: raise ValueError(f"Denklem (19): uyumluluk kaydi eksik: {(ka,kb,h)}")
                        if _int(entry.get("v_kkh_binary"),-1) != 1:
                            violations.append((19,left,ka,kb,h))
        # Reconstruct explicit binary w values on the SAME theta grid for
        # Eq17, Eq18 and Eq19. All triples, including zero-occupancy triples,
        # are checked. This is a post-solve exhaustive certificate, not an
        # extra decision variable; interval constraints enforce it during solve.
        checked_theta = 0
        for theta in range(limit):
            checked_theta += 1
            active_at_theta = [r for r in selected if r["start_min"] <= theta < r["end_min"]]
            w = {}
            for k in K:
                for h in H:
                    for l in range(1, int(mm[h,]["pos_h"]) + 1):
                        w[k,h,l] = int(any(r["mold"] == k and r["machine"] == h and
                                           r["position"] == l for r in active_at_theta))
                # Eq17 counts mold copies at each machine-position.
                count = sum(w[k,h,l] for h in H for l in range(1,int(mm[h,]["pos_h"])+1))
                if count > int(mold[k,]["nm_k_units"]):
                    violations.append((17,theta,k,count,int(mold[k,]["nm_k_units"])))
            for h in H:
                positions = range(1,int(mm[h,]["pos_h"])+1)
                for l in positions:
                    if sum(w[k,h,l] for k in K) > 1:
                        violations.append((18,theta,h,l))
                for i,k in enumerate(K):
                    for kp in K[i+1:]:
                        vrow = pair.get((k,kp,h))
                        if vrow is None:
                            raise ValueError(f"Denklem (19): uyumluluk eksik: {(k,kp,h)}")
                        v = int(vrow["v_kkh_binary"])
                        for l in positions:
                            for lp in positions:
                                if w[k,h,l] + w[kp,h,lp] > 1 + v:
                                    violations.append((19,theta,k,kp,h,l,lp))
        mold_audit_rows.append(dict(week=t, status="PASS" if not violations else "FAIL",
            eq17_19_violation_count=len(violations), violations=str(violations[:10]),
            time_unit="integer minute", occupancy_intervals=len(selected),
            theta_checked=checked_theta, w_definition="OR of assigned active half-open lot intervals",
            eq17_19_equivalence="PROVEN_FOR_INTEGER_MINUTE_HALF_OPEN_INTERVALS" if not violations else "FAILED"))
        if violations:
            raise RuntimeError(f"Denklem (17)-(19) kalip kullanimi ihlali: {violations[:5]}")

        # Independently reconcile the objective's setup component with the
        # exported, actual immediate-successor arcs, not all lot pairs.
        chosen_arcs = [r for r in transition_rows if r["week"] == t]
        arc_setup_total = sum(int(r["setup_min"]) for r in chosen_arcs)
        solver_setup_total = solver.Value(total_setup) if setup_terms else 0
        if arc_setup_total != solver_setup_total:
            raise RuntimeError(f"Denklem (2): {t} direct z setup mismatch: {arc_setup_total} != {solver_setup_total}")
        original_weights = {k: Fraction(str(W[k])) for k in ("M_U", "lambda", "mu")}
        original_objective = (original_weights["M_U"] * sum(solver.Value(uv) for uv in U.values())
                              + original_weights["lambda"] * solver.Value(cmax)
                              + original_weights["mu"] * arc_setup_total)
        if abs(float(original_objective * eq2_scale) - solver.ObjectiveValue()) > 1e-6:
            raise RuntimeError(f"Denklem (2): {t} objective terms disagree with solver")
        objective_rows.append(dict(week=t, status=week_status[t],
            objective_scaled=solver.ObjectiveValue(),
            best_bound_scaled=solver.BestObjectiveBound(),
            common_scale=eq2_scale,
            objective_original_units=solver.ObjectiveValue()/eq2_scale,
            best_bound_original_units=solver.BestObjectiveBound()/eq2_scale,
            U_total=sum(solver.Value(uv) for uv in U.values()),
            cmax_min=solver.Value(cmax), setup_total_min=solver_setup_total, setup_transition_count=len(chosen_arcs), objective_reconstructed_original=str(original_objective), setup_z_reconciliation="PASS"))
        for p, uv in U.items():
            val = solver.Value(uv)
            u_values.append(dict(product=p, week=t, shortage=val))
            if val > 0:
                shortfalls.append(dict(product=p, week=t, missing_qty=val))

    return {
        "status": week_status,
        "rows": all_rows,
        "sequence_transitions": transition_rows,
        "mold_occupancy": mold_occupancy_rows,
        "mold_audit": mold_audit_rows,
        "time_equation_audit": time_audit_rows,
        "shortfalls": shortfalls,
        "all_scheduled": len(shortfalls) == 0,
        "u_values": u_values,
        "objective_audit": objective_rows,
        "diagnostics": diagnostics,
        "mode": f"drop={allow_drop_lots},pair={enforce_pair_compat},seq={enforce_seq_setup},h={horizon_scale}",
    }


def certify_two_stage_optimality(data, plan, schedule, stage1_seconds=45, exclusions=None):
    """Sound sufficient certificate for the LEXICOGRAPHIC pair (Z1, sum_t Z2_t).

    The Word document specifies separate objectives, not a combined scalar
    objective. This certificate must NEVER be described as global optimality
    of an unspecified integrated scalar Word objective.

    Sufficient conditions: exact MILP optimum; every weekly CP-SAT optimum;
    and a second exact MILP proves that no DIFFERENT x vector can achieve
    the same or a lower Z1. No-good excludes only x, not other auxiliaries.
    """
    cert = dict(status="NOT_PROVEN", word_integrated_global_optimality_proven=False,
                conditional_lexicographic_optimality_proven=False,
                criterion="lexicographic (Z1, sum_t Z2_t), fixed LOTS, integer-minute time",
                reason="Certificate prerequisites not satisfied", master_status=(plan or {}).get("status"),
                weekly_status=(schedule or {}).get("status", {}),
                uniqueness_status="NOT_RUN", alternative_master_objective=None,
                incumbent_master_objective=(plan or {}).get("objective"),
                weekly_objective_sum=None, proof_steps=[])
    if not plan or plan.get("status") != "OPTIMAL" or not plan.get("weighted_objective_proven"):
        cert["reason"] = "First-stage MILP optimality not certified"
        return cert
    if not schedule:
        cert["reason"] = "No second-stage solution"
        return cert
    T=list(data.get("_sets",{}).get("T",[]))
    statuses=schedule.get("status",{})
    if set(statuses)!=set(T) or any(statuses[t] not in ("OPTIMAL","EMPTY") for t in T):
        cert["reason"]="Every week must have CP-SAT OPTIMAL or genuinely EMPTY status"
        return cert
    objectives=schedule.get("objective_audit",[])
    solved_weeks={t for t in T if statuses[t]=="OPTIMAL"}
    if {r.get("week") for r in objectives} != solved_weeks or len(objectives)!=len(solved_weeks):
        cert["reason"]="Missing or duplicate weekly objective certificates"
        return cert
    if any(r.get("status")!="OPTIMAL" or r.get("setup_z_reconciliation")!="PASS" for r in objectives):
        cert["reason"]="Incomplete CP-SAT objective or setup reconciliation"
        return cert
    cert["weekly_objective_sum"]=sum(float(r["objective_original_units"]) for r in objectives)
    cert["proof_steps"].append("Every independent weekly fixed-master subproblem solved to OPTIMAL")
    vector={(r["product"],r["week"]):int(r["production"]) for r in plan.get("rows",[])}
    required={(p,t) for p in data["_sets"]["I"] for t in T}
    if set(vector)!=required:
        cert["reason"]="Incomplete integer master vector"
        return cert
    if exclusions:
        cert["reason"]="Feedback exclusions exist; their validity and completeness require a separate integrated proof"
        return cert
    # SCIP optimizes over ALL other master variables with x != incumbent.
    alternate=stage1(data,stage1_seconds,cuts=None,allow_mat_shortage=False,
                     relax_terminal=False,no_good_plans=[vector])
    cert["uniqueness_status"]=alternate.get("status")
    if alternate.get("status")=="INFEASIBLE":
        cert["proof_steps"].append("No other integer master production vector exists")
    elif alternate.get("status")=="OPTIMAL" and alternate.get("weighted_objective_proven"):
        alt=float(alternate["objective"]); incumbent=float(plan["objective"])
        cert["alternative_master_objective"]=alt
        # Conservative floating comparison: avoid false proof at a near tie.
        tol=1e-7*max(1.0,abs(alt),abs(incumbent))
        if alt <= incumbent + tol:
            cert["reason"]="Another master x has equal or numerically indistinguishable Z1; its Z2 was not globally compared"
            return cert
        cert["proof_steps"].append("All alternative x have strictly larger certified Z1 (within numerical tolerance)")
    else:
        cert["reason"]="Alternative-master MILP was not proved OPTIMAL/INFEASIBLE"
        return cert
    cert["status"]="PROVEN_CONDITIONAL_LEXICOGRAPHIC"
    cert["conditional_lexicographic_optimality_proven"]=True
    cert["reason"]=("Unique optimal master x and optimal weekly schedules prove the lexicographic "
                    "pair only, assuming fixed LOTS, exact stage formulations and no cross-week schedule coupling. "
                    "Not a proof for an unspecified integrated Word objective.")
    return cert

def solve(data, stage1_seconds=45, stage2_seconds=20, max_feedback=10):
    """Certified feasibility feedback using exact no-good master cuts.

    A CP-SAT INFEASIBLE result proves the entire fixed integer x_it plan
    cannot be scheduled by the current deterministic lot generator. Excluding
    precisely that plan is valid. UNKNOWN/FEASIBLE are NEVER infeasibility
    certificates. This is not an integrated global-optimality certificate.
    """
    if not isinstance(max_feedback, int) or not 0 <= max_feedback <= 100:
        raise ValueError("max_feedback 0 ile 100 arasinda tamsayi olmali")
    exclusions = []
    feedback = []
    last_plan = None
    last_schedule = None
    for iteration in range(max_feedback + 1):
        plan = stage1(data, stage1_seconds, cuts=None,
                      allow_mat_shortage=False, relax_terminal=False,
                      no_good_plans=exclusions)
        last_plan = plan
        if plan.get("status") != "OPTIMAL" or not plan.get("weighted_objective_proven", False):
            feedback.append(dict(iteration=iteration, plan_status=plan.get("status"),
                                 action="STOP_MASTER_NOT_PROVEN", cut_type="NONE"))
            break
        master_vector = {(r["product"],r["week"]):int(r["production"]) for r in plan["rows"]}
        if len(master_vector) != len(data["_sets"]["I"]) * len(data["_sets"]["T"]):
            raise RuntimeError("Eksik master x_it vektoru; kesme uretilmedi")
        schedule = stage2(data, plan["rows"], stage2_seconds,
                          allow_drop_lots=False, enforce_pair_compat=True,
                          enforce_seq_setup=True, enforce_lot_bounds=True,
                          horizon_scale=1.0)
        last_schedule = schedule
        statuses = schedule.get("status", {})
        nonempty = [v for v in statuses.values() if v != "EMPTY"]
        if any(v == "INFEASIBLE" for v in nonempty):
            # Proof pertains to this full integer master vector, not a
            # guessed componentwise upper bound or a relaxed target.
            if iteration == max_feedback:
                feedback.append(dict(iteration=iteration, plan_status=plan["status"],
                                     schedule_status=str(statuses), action="STOP_ITERATION_LIMIT",
                                     cut_type="NONE", certified_infeasible=True))
                break
            if master_vector in exclusions:
                raise RuntimeError("Tekrarlanan uygulanamaz master plani")
            exclusions.append(master_vector)
            feedback.append(dict(iteration=iteration, plan_status=plan["status"],
                                 schedule_status=str(statuses), action="ADD_CERTIFIED_NO_GOOD",
                                 cut_type="EXACT_INTEGER_VECTOR", cut_count=len(exclusions),
                                 excluded_x=str(master_vector), certified_infeasible=True))
            continue
        if any(v not in ("OPTIMAL", "FEASIBLE", "EMPTY") for v in nonempty):
            feedback.append(dict(iteration=iteration, plan_status=plan["status"],
                                 schedule_status=str(statuses), action="STOP_UNPROVEN_SUBPROBLEM",
                                 cut_type="NONE", certified_infeasible=False))
            break
        # U_i > 0 is a legitimate feasible solution to Eq. (11), not an
        # infeasibility certificate. Record it and preserve the incumbent.
        if not schedule.get("all_scheduled", False):
            feedback.append(dict(iteration=iteration, plan_status=plan["status"],
                                 schedule_status=str(statuses), action="ACCEPT_FEASIBLE_WITH_U",
                                 total_U=sum(int(r["shortage"]) for r in schedule.get("u_values", [])),
                                 cut_type="NONE", certified_infeasible=False,
                                 global_optimality_proven=False))
            break
        feedback.append(dict(iteration=iteration, plan_status=plan["status"],
                             schedule_status=str(statuses), action="ACCEPT_FEASIBLE_SCHEDULE",
                             cut_type="NONE", certified_infeasible=False,
                             global_optimality_proven=False))
        break
    certificate = certify_two_stage_optimality(
          data, last_plan, last_schedule, stage1_seconds=stage1_seconds,
          exclusions=exclusions)
    certificate["excluded_plans"] = len(exclusions)
    return {"plan":last_plan,"schedule":last_schedule,"feedback":feedback,
              "feedback_method":"CERTIFIED_INTEGER_NO_GOOD",
              "global_optimality_proven":False,
              "global_certificate":certificate}
