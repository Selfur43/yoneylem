def audit_rows():
    return [
        {"equation": 1, "name": "Aşama 1 Amaç Fonksiyonu", "status": "NOT_INDEPENDENTLY_VERIFIED",
         "note": "L_itd = sum of outstanding cohorts with age >= d; weighted Eq(1) recomputed from solution; B0>0 requires initial age breakdown"},
        {"equation": 2, "name": "Aşama 2 Amaç Fonksiyonu", "status": "NOT_INDEPENDENTLY_VERIFIED",
         "note": "M_U*sum(U_i) + lambda*Cmax + mu*sum(s_bb'kh * z_bb'hl)"},
        {"equation": 3, "name": "Eksik Hedef Tanımı (U_i)", "status": "NOT_INDEPENDENTLY_VERIFIED",
         "note": "U_i = max(0, X_i^MPS - sum_{b in B_i} q_b) çizelgeleme sonrası hesaplanır"},
        {"equation": 4, "name": "Öncelik Katsayıları", "status": "NOT_INDEPENDENTLY_VERIFIED",
         "note": "Word Eq(1) single weighted solve; M_B>M_L>0 checked. Finite coefficients do not certify lexicographic dominance."},
        {"equation": 5, "name": "Talep-Stok-Gecikme Dengesi", "status": "NOT_INDEPENDENTLY_VERIFIED",
         "note": "I_it - B_it = I_{i,t-1} - B_{i,t-1} + x_it - d_it"},
        {"equation": 6, "name": "Üretim-Hazırlık Bağlantısı", "status": "NOT_INDEPENDENTLY_VERIFIED",
         "note": "L_i*y_it <= x_it <= M_it*y_it"},
        {"equation": 7, "name": "Kaynak Kapasitesi Kısıtı", "status": "NOT_INDEPENDENTLY_VERIFIED",
         "note": "sum(a_ir*x_it + sigma_ir*y_it) <= C_rt + OT_rt; RESOURCE_PRODUCT ve RESOURCE_WEEK tamlik kontrolu"},
        {"equation": 8, "name": "Kritik Bileşen Dengesi", "status": "NOT_INDEPENDENTLY_VERIFIED",
         "note": "S_ct = S_{c,t-1} + R_ct - sum(b_ci*x_it), S_ct >= 0; MATERIAL_MASTER, MATERIAL_RECEIPTS, BOM_FULL tamlik kontrolu"},
        {"equation": 9, "name": "Emniyet ve Terminal Koşulları", "status": "NOT_INDEPENDENTLY_VERIFIED",
         "note": "I_it >= SS_it; B_iT <= B_i^term; I_iT <= I_i^term (DEMAND_STOCK.terminal_max_units zorunlu). Kod eslestirmesi yapildi, bagimsiz cozum testi ayridir."},
        {"equation": 10, "name": "Aşama 1 Değişken Alanları", "status": "NOT_INDEPENDENTLY_VERIFIED",
         "note": "x,I,B in Z+, y in {0,1}, OT,S,L and cohort-served in R+"},
        {"equation": 11, "name": "Aşama 1 Hedef Tamamlama", "status": "NOT_INDEPENDENTLY_VERIFIED",
         "note": "LOTS sayfasindaki sabit B_it uzerinden; n*min_lot <= X_it gerekli kosul, n*max_lot < X_it ise U_it alt siniri; tam cizelge uygunlugu ayrica CP-SAT ile test edilir;  sum(q_b)+U_it=X_it^MPS; q_b CP-SAT tamsayi karar degiskeni"},
        {"equation": 12, "name": "Tek Atama Kısıtı", "status": "NOT_INDEPENDENTLY_VERIFIED",
         "note": "sum a_bkhl=1; LOTS icindeki her lot zorunlu atanir, otomatik lot sayisi uretilmez"},
        {"equation": 13, "name": "Fiziksel Uyumluluk", "status": "NOT_INDEPENDENTLY_VERIFIED",
         "note": "a_bkhl <= g_{i(b),k} * c_kh; MOLD_PRODUCT, MOLD_MACHINE, CURE_TIME tamlik kontrolu"},
        {"equation": 14, "name": "İşlem Süresi ve Başlangıç Hazırlığı", "status": "NOT_INDEPENDENTLY_VERIFIED",
         "note": "CT_b-ST_b = tau_ih*q_b+eta_bkhl; eta only on first lot per position; integer-minute coefficients required; independent solution residual in SureDenklem14; continuous-time equivalence only conditional"},
        {"equation": 15, "name": "Ufuk Kısıtı", "status": "NOT_INDEPENDENTLY_VERIFIED",
         "note": "0 <= ST_b <= CT_b <= Horizon"},
        {"equation": 16, "name": "Gerçek ardışık lot geçişi z_{bb'hl}", "status": "NOT_INDEPENDENTLY_VERIFIED",
         "note": "ST_{b'} >= CT_b + s_{bb'kh} - M*(1 - z_{bb'hl}) + NoOverlap"},
        {"equation": 17, "name": "Kalıp Adedi (w_{khl theta})", "status": "NOT_INDEPENDENTLY_VERIFIED",
         "note": "sum_{h,l} w_{khl theta} <= nm_k (AddCumulative + tam dakika-indeksli cozum denetimi)"},
        {"equation": 18, "name": "Pozisyon Kapasitesi", "status": "NOT_INDEPENDENTLY_VERIFIED",
         "note": "sum_k w_{khl theta} <= 1 (AddNoOverlap + dakika denetimi)"},
        {"equation": 19, "name": "Eş Zamanlı Kalıp Uyumu", "status": "NOT_INDEPENDENTLY_VERIFIED",
         "note": "w_{khl theta} + w_{k'hl' theta} <= 1 + v_{kk'h}; MOLD_PAIR_COMPAT tamlik ve simetri kontrolu"},
        {"equation": 20, "name": "Cmax Kısıtı", "status": "NOT_INDEPENDENTLY_VERIFIED",
         "note": "Cmax >= CT_b"},
    ]


def feedback_audit(feedback):
    """Check that every generated cut was based on certified infeasibility."""
    return [{"iteration":r.get("iteration"),"action":r.get("action"),
             "cut_validity":("CERTIFIED_NO_GOOD" if r.get("action")=="ADD_CERTIFIED_NO_GOOD" and r.get("certified_infeasible") is True else
                             "INVALID_CUT" if r.get("action")=="ADD_CERTIFIED_NO_GOOD" else "NO_CUT")} for r in feedback]


def denklem2_katsayi_denetimi(values):
    from model import _eq2_exact_coefficients
    coeff, scale = _eq2_exact_coefficients(values)
    return dict(original={k: str(values[k]) for k in ("M_U", "lambda", "mu")}, scaled=dict(zip(("M_U", "lambda", "mu"), coeff)), common_scale=scale)


def independent_20_equation_audit(data, plan, schedule, tolerance=1e-7):
    """Post-solve checks using exported numeric values, never solver assertions.

    NOT_CHECKABLE is mandatory when a variable or coefficient is not exported.
    These residual checks are not a proof of equivalence to the Word formulation.
    """
    baseline = {r["equation"]: r for r in audit_rows()}
    checks = {n: [] for n in range(1, 21)}
    def add(n, ok, detail, residual=None):
        checks[n].append((bool(ok), str(detail), residual))
    if not plan or not schedule:
        return [dict(equation=n, name=baseline[n]["name"], status="NOT_CHECKABLE",
                     evidence="MILP/CP-SAT result absent", residual=None) for n in range(1,21)]
    prow = plan.get("rows", [])
    srow = schedule.get("rows", [])
    short = {(r["product"],r["week"]):int(r["shortage"]) for r in schedule.get("u_values", [])}
    targets = {(r["product"],r["week"]):int(r["production"]) for r in prow}
    qty = {}
    for r in srow:
        key=(r["product"],r["week"])
        qty[key]=qty.get(key,0)+int(r["quantity"])
        st=float(r["start_min"]); ct=float(r["end_min"])
        add(10, int(r["quantity"])>=0 and st>=0 and ct>=0, f"lot={r['lot']} variable domains")
        add(12, bool(r.get("mold")) and bool(r.get("machine")) and r.get("position") is not None,
            f"lot={r['lot']} selected resource")
        add(14, abs((ct-st)-float(r["duration"]))<=tolerance,
            f"lot={r['lot']} CT-ST-duration",(ct-st)-float(r["duration"]))
        add(15, 0<=st<=ct, f"lot={r['lot']} nonnegative time order")
        if "first_on_position" in r and "initial_setup_min" in r:
            add(14, bool(r["first_on_position"]) or float(r["initial_setup_min"]) == 0,
                f"lot={r['lot']} non-first eta must be zero",r["initial_setup_min"])

    for key,target in targets.items():
        if key in short:
            delta=qty.get(key,0)+short[key]-target
            add(11,delta==0,f"product/week={key} sum(q)+U-X",delta)
            add(3,short[key]>=0,f"product/week={key} U domain",short[key])
    for r in schedule.get("sequence_transitions", []):
        gap=float(r["successor_start_min"])-float(r["predecessor_end_min"])-float(r["setup_min"])
        add(16,gap>=-tolerance,f"{r['predecessor']} -> {r['successor']}",gap)
    for r in schedule.get("time_equation_audit", []):
        # Existing audit may use varying column names; never infer a PASS.
        if "violation" in r:
            add(14,abs(float(r["violation"]))<=tolerance,str(r.get("lot","duration")),r["violation"])
    for n in (17,18,19):
        # Independently reconstruct overlap for position capacity (18).
        if n==18:
            for i,x in enumerate(srow):
                for y in srow[i+1:]:
                    if x["week"]==y["week"] and x["machine"]==y["machine"] and x["position"]==y["position"]:
                        overlap=min(x["end_min"],y["end_min"])-max(x["start_min"],y["start_min"])
                        add(18,overlap<=0,f"{x['lot']} / {y['lot']} overlap",max(0,overlap))
    if data and srow:
        molds = {str(r["mold"]):int(r["nm_k_units"]) for r in data.get("MOLD_MASTER", [])}
        compat = {(str(r["mold_1"]),str(r["mold_2"]),str(r["machine"])):int(r["v_kkh_binary"])
                  for r in data.get("MOLD_PAIR_COMPAT", [])}
        weeks = sorted({r["week"] for r in srow})
        for week in weeks:
            wr = [r for r in srow if r["week"]==week]
            boundaries = sorted({int(v) for r in wr for v in (r["start_min"],r["end_min"])})
            for theta in boundaries[:-1]:
                active=[r for r in wr if r["start_min"]<=theta<r["end_min"]]
                for mold,nm in molds.items():
                    count=sum(r["mold"]==mold for r in active)
                    add(17,count<=nm,f"{week}/{theta} mold={mold} count={count} <= {nm}",max(0,count-nm))
                for i,x in enumerate(active):
                    for y in active[i+1:]:
                        if x["machine"]!=y["machine"] or x["mold"]==y["mold"]:
                            continue
                        key=(str(x["mold"]),str(y["mold"]),str(x["machine"]))
                        if key not in compat:
                            add(19,False,f"missing compatibility {key}")
                        else:
                            v=compat[key]
                            add(19,v==1,f"{week}/{theta} {key} v={v}",1-v)
    for r in schedule.get("objective_audit", []):
        if r.get("common_scale",0)>0:
            diff=float(r["objective_scaled"])/float(r["common_scale"])-float(r["objective_original_units"])
            add(2,abs(diff)<=tolerance,f"week={r['week']} scaled objective",diff)
    results=[]
    for n in range(1,21):
        tests=checks[n]
        results.append(dict(equation=n,name=baseline[n]["name"],
            status=("FAIL" if any(not t[0] for t in tests) else "PASS_PARTIAL" if tests else "NOT_CHECKABLE"),
            evidence="; ".join(t[1] for t in tests[:8]) if tests else "Required original variables/coefficients or complete independent reconstruction unavailable",
            residual=max((abs(float(t[2])) for t in tests if isinstance(t[2],(int,float))),default=None),
            tests=len(tests),
            scope="Only exported observable terms; PASS_PARTIAL is not full equation verification"))
    return results


def independent_excel_equation_audit(data, plan, schedule, tolerance=1e-7):
    """Independent residuals from Excel-derived data and exported decisions.

    Every equation has one row; PASS_PARTIAL never asserts full Word equivalence.
    Missing decisions, coefficients, or incomplete weeks remain NOT_CHECKABLE.
    """
    from collections import defaultdict
    from fractions import Fraction
    names={r['equation']:r['name'] for r in audit_rows()}
    checks=defaultdict(list)
    def check(n,label,lhs,rhs,relation='eq'):
        lhs=float(lhs);rhs=float(rhs)
        residual=lhs-rhs
        ok=abs(residual)<=tolerance if relation=='eq' else residual<=tolerance if relation=='le' else residual>=-tolerance
        checks[n].append((ok,label,residual))
    if not plan or not schedule:
        return [dict(equation=n,name=names[n],status='NOT_CHECKABLE',tests=0,evidence='Both solved stages required') for n in range(1,21)]
    P=data.get('_sets',{}).get('I',[]);T=data.get('_sets',{}).get('T',[])
    D={(r['product'],r['week']):r for r in data.get('DEMAND_STOCK',[])}
    rows={(r['product'],r['week']):r for r in plan.get('rows',[])}
    cap={(r['resource'],r['week']):r for r in data.get('RESOURCE_WEEK',[])}
    rp={(r['resource'],r['product']):r for r in data.get('RESOURCE_PRODUCT',[])}
    overtime={(r['resource'],r['week']):r for r in plan.get('capacity',[])}
    mat={(r['component'],r['week']):r for r in plan.get('material',[])}
    master={r['component']:r for r in data.get('MATERIAL_MASTER',[])}
    rec={(r['component'],r['week']):r for r in data.get('MATERIAL_RECEIPTS',[])}
    bom={(r['component'],r['product']):r for r in data.get('BOM_FULL',[])}
    for p in P:
        for ti,t in enumerate(T):
            key=(p,t)
            if key not in rows or key not in D:continue
            r=rows[key];par=D[key]
            x=float(r['production']);I=float(r['inventory']);B=float(r['backlog']);y=float(r['setup'])
            check(10,str(key)+' x>=0',x,0,'ge');check(10,str(key)+' y binary',y,round(y))
            check(6,str(key)+' min batch',x,float(par.get('min_batch_units',0))*y,'ge')
            check(6,str(key)+' max batch',x,float(par['M_it_units'])*y,'le')
            check(9,str(key)+' safety',I,float(par['SS_it_units']),'ge')
            if ti==len(T)-1 and par.get('terminal_max_units') is not None:
                check(9,str(key)+' terminal',I,float(par['terminal_max_units']),'le')
            prev=rows.get((p,T[ti-1])) if ti else None
            if ti==0 or prev:
                ip=float(prev['inventory']) if prev else float(par['I0_units'])
                bp=float(prev['backlog']) if prev else float(par['B0_units'])
                check(5,str(key)+' balance',I-B,ip-bp+x-float(par['d_it_units']))
    for (resource,t),r in cap.items():
        if (resource,t) not in overtime or any((p,t) not in rows or (resource,p) not in rp for p in P):continue
        lhs=sum(float(rp[resource,p]['a_ir_min_per_unit'])*float(rows[p,t]['production'])+float(rp[resource,p]['sigma_ir_min_setup'])*float(rows[p,t]['setup']) for p in P)
        check(7,f'{resource}/{t}',lhs,float(r['C_rt_min'])+float(overtime[resource,t]['overtime']),'le')
    for c,m in master.items():
        for ti,t in enumerate(T):
            if (c,t) not in mat or (c,t) not in rec or any((c,p) not in bom or (p,t) not in rows for p in P):continue
            prev=mat.get((c,T[ti-1])) if ti else None
            if ti and prev is None:continue
            previous=float(prev['stock']) if prev else float(m['S_c0_units'])
            rhs=previous+float(rec[c,t]['R_ct_units'])-sum(float(bom[c,p]['b_ci_units_per_product'])*float(rows[p,t]['production']) for p in P)
            check(8,f'{c}/{t}',float(mat[c,t]['stock']),rhs)
    lots=data.get('LOTS',[])
    defined={str(r['lot']):r for r in lots}
    scheduled=schedule.get('rows',[])
    bylot={str(r['lot']):r for r in scheduled}
    short={(r['product'],r['week']):r for r in schedule.get('u_values',[])}
    for lot,r in bylot.items():
        check(10,f'{lot} q positive',float(r['quantity']),1,'ge')
        check(15,f'{lot} time order',float(r['end_min']),float(r['start_min']),'ge')
        if lot in defined:
            check(12,f'{lot} assignment',int(bool(r.get('mold')) and bool(r.get('machine')) and r.get('position') is not None),1)
            if (defined[lot]['product'],defined[lot]['week'])!=(r['product'],r['week']):check(12,f'{lot} product/week',0,1)
        ct=next((x for x in data.get('CURE_TIME',[]) if x['product']==r['product'] and x['machine']==r['machine']),None)
        if ct:
            rhs=float(ct['tau_ih_min_per_unit'])*float(r['quantity'])+float(r.get('initial_setup_min',0))
            check(14,f'{lot} tau*q+eta',float(r['end_min'])-float(r['start_min']),rhs)
        mold=next((x for x in data.get('MOLD_PRODUCT',[]) if x['product']==r['product'] and x['mold']==r['mold']),None)
        machine=next((x for x in data.get('MOLD_MACHINE',[]) if x['mold']==r['mold'] and x['machine']==r['machine']),None)
        if mold and machine:check(13,f'{lot} compatibility',float(mold['g_ik_binary'])*float(machine['c_kh_binary']),1)
    if defined and schedule.get('status') and all(v in ('OPTIMAL','FEASIBLE','EMPTY') for v in schedule['status'].values()):
        check(12,'all LOTS assigned',len(bylot),len(defined))
    for key,r in short.items():
        if key in rows:
            q=sum(float(v['quantity']) for v in scheduled if (v['product'],v['week'])==key)
            check(11,f'{key} q+U=X',q+float(r['shortage']),float(rows[key]['production']))
            check(3,f'{key} U>=0',float(r['shortage']),0,'ge')
    setup_map={(r['product_from'],r['product_to'],r['mold'],r['machine']):r for r in data.get('SEQ_SETUP',[])}
    for r in schedule.get('sequence_transitions',[]):
        key=(r.get('predecessor_product'),r.get('successor_product'),r['successor_mold'],r['machine'])
        if key not in setup_map:
            check(16,f'{r["week"]} missing SEQ_SETUP {key}',0,1)
        else:
            check(16,f'{r["week"]} {r["predecessor"]}->{r["successor"]} setup source',float(r['setup_min']),float(setup_map[key]['s_ij_kh_min']))
        check(16,f'{r["week"]} {r["predecessor"]}->{r["successor"]} gap',float(r['successor_start_min']),float(r['predecessor_end_min'])+float(r['setup_min']),'ge')
    weights={r['parameter']:Fraction(str(r['value'])) for r in data.get('OBJECTIVE_WEIGHTS',[])}
    if all(k in weights for k in ('M_U','lambda','mu')):
        for obj in schedule.get('objective_audit',[]):
            t=obj['week']; arcs=[r for r in schedule.get('sequence_transitions',[]) if r['week']==t]
            reconstructed=sum(int(r['setup_min']) for r in arcs)
            check(2,f'{t} sum s*z',reconstructed,float(obj['setup_total_min']))
            rhs=weights['M_U']*int(obj['U_total'])+weights['lambda']*int(obj['cmax_min'])+weights['mu']*reconstructed
            check(2,f'{t} Word objective',float(rhs),float(obj['objective_original_units']))
    # Preserve independent interval/overlap checks from the prior auditor.
    previous=independent_20_equation_audit(data,plan,schedule,tolerance)
    for r in previous:
        if r['equation'] in (17,18,19) and r.get('tests',0):
            if r['status']=='FAIL':checks[r['equation']].append((False,'independent occupancy failure',r.get('residual')))
            elif r['status']=='PASS_PARTIAL':checks[r['equation']].append((True,'independent occupancy verified',0))
    result=[]
    for n in range(1,21):
        ts=checks[n]
        result.append(dict(equation=n,name=names[n],status='FAIL' if any(not x[0] for x in ts) else 'PASS_PARTIAL' if ts else 'NOT_CHECKABLE',tests=len(ts),max_abs_residual=max((abs(float(x[2])) for x in ts if x[2] is not None),default=None),evidence='; '.join(x[1] for x in ts[:10]) if ts else 'Required exported decision/Excel parameter missing or equation is a model-level objective/domain assertion',scope='Partial numeric residual checks, not full mathematical equivalence'))
    return result


def global_certificate_audit(result):
    """Reject any claim that a conditional pair is a Word-wide global proof."""
    c=(result or {}).get("global_certificate") or {}
    status=c.get("status","NOT_PROVEN")
    consistent=(not c.get("word_integrated_global_optimality_proven",False)
                and (status!="PROVEN_CONDITIONAL_LEXICOGRAPHIC"
                     or c.get("conditional_lexicographic_optimality_proven") is True))
    return {"status":"PASS" if consistent else "FAIL", "reported_status":status,
            "word_integrated_global_optimality_proven":False,
            "scope":c.get("criterion"),"reason":c.get("reason")}
