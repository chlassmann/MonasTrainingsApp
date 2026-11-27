#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Repliziert trainerActualApply_ (V7.29.20) offline gegen die beiden Upload-XLSX.
Modes: check = nur analysieren, fix = Stagebuch patchen."""
import sys, json, hashlib, uuid, datetime
import openpyxl

BASE = "C:/Mistral/Mona's Trainingsplan"
STAGE = BASE + "/Upload_Trainingstagebuch_Clean.xlsx"
TRAINER = BASE + "/Upload_Trainingslog_Mona.xlsx"
TRAINER_ID = "1oiePyNhiiDC_EvDYanE1H1Pd80cUV2mKKxIzgsAwyiM"
STARTS = [50, 98, 146, 195, 244, 292, 340]
WEEK_STRIDE = 67
SOURCE = "TRAINER_V719"
MAIN = "MAIN"

def norm(v):
    s = "" if v is None else str(v).strip()
    return s if s else MAIN

def v5bool(v):
    return v is True or str(v).lower() in ("true", "wahr") or str(v) == "1"

def onum(v):
    if v is None or v == "": return None
    if isinstance(v, bool) or isinstance(v, datetime.datetime): return None
    if isinstance(v, (int, float)): return float(v) if isinstance(v, float) else v
    s = str(v).strip().replace(",", ".")
    try:
        f = float(s)
        return f
    except ValueError:
        return None

def _numkey(v):
    n = onum(v)
    if n is None: return ""
    f = float(n)
    return int(f) if f == int(f) else f

def vkey(weight, reps):
    return json.dumps([_numkey(weight), _numkey(reps)])

def prefix(week, unit, pos, setnr, ppid):
    h = hashlib.sha256(f"{TRAINER_ID}|{week}|{unit}|{pos}|{setnr}|{ppid or ''}".encode()).hexdigest()[:24]
    return f"TR719-{h}-"

def same_plan_position(s, plan):
    if norm(s.get("Trainingsplan_ID")) != norm(plan.get("Trainingsplan_ID")): return False
    a, b = str(s.get("Planposition_ID") or ""), str(plan.get("Planposition_ID") or "")
    if a and b: return a == b
    return onum(s.get("Position")) == onum(plan.get("Position")) and str(s.get("Uebung_ID")) == str(plan.get("Uebung_ID"))

def load_stage():
    wb = openpyxl.load_workbook(STAGE, read_only=True)
    def rows(name):
        ws = wb[name]
        it = ws.iter_rows(values_only=True)
        hdr = list(next(it))
        return [dict(zip(hdr, r)) for r in it if any(v is not None for v in r)]
    out = {n: rows(n) for n in ["Trainingssaetze", "Trainingssessions", "Trainingsplan_Coach", "Trainingsplaene"]}
    wb.close()
    return out

def load_trainer():
    wb = openpyxl.load_workbook(TRAINER, read_only=True)
    sheets = {}
    for name in wb.sheetnames:
        ws = wb[name]
        sheets[name] = [[c for c in r] for r in ws.iter_rows(values_only=True)]
    wb.close()
    return sheets

def cell(sheet, row, col):  # 1-based
    if row-1 < len(sheet) and col-1 < len(sheet[row-1]):
        return sheet[row-1][col-1]
    return None

def parse_sets(sheet, row, base_col):
    # base_col = 15+off (1-based); weight at +25, reps at +28..+37; two groups row,row+1
    groups = []
    for r in (row, row+1):
        groups.append({"row": r, "weight": cell(sheet, r, base_col+25),
                       "reps": [cell(sheet, r, base_col+28+i) for i in range(10)]})
    sets, errors = [], []
    for g in groups:
        wtext = "" if g["weight"] is None else str(g["weight"]).strip()
        has_weight = bool(wtext) and wtext.lower().rstrip(".") not in ("kg", "x")
        weight = onum(g["weight"]) if has_weight else None
        gap = False
        for i in range(10):
            x = g["reps"][i]
            filled = x is not None and x != ""
            if not filled:
                gap = True; continue
            reps = onum(x)
            if reps is None or float(reps) != int(reps) or reps < 1 or reps > 100:
                errors.append(f"Wdh Gruppe {g['row']} S{i+1} ungueltig"); continue
            sets.append({"weight": weight, "reps": int(reps), "trainerRow": g["row"]})
            gap = False
    for i, s in enumerate(sets): s["setNr"] = i+1
    return sets, errors

def analyze():
    st = load_stage()
    tr = load_trainer()
    registry = {norm(r["Trainingsplan_ID"]): r for r in st["Trainingsplaene"]}
    plans_all = st["Trainingsplan_Coach"]
    saetze = st["Trainingssaetze"]
    sessions = st["Trainingssessions"]
    report = []
    weeks = sorted({int(onum(p["Woche"])) for p in plans_all if onum(p["Woche"])})
    for plan_id in sorted({norm(p["Trainingsplan_ID"]) for p in plans_all}):
        plans = [p for p in plans_all if norm(p["Trainingsplan_ID"]) == plan_id]
        base_tab = registry.get(plan_id, {}).get("Template_Tab") or ("Trainingsplan- Template - Mona" if plan_id == MAIN else None)
        for w in weeks:
            first = 1 + ((w-1)//10)*10
            sheet_name = base_tab if first == 1 else "Trainingsplan- Woche 11-20"
            if sheet_name not in tr:
                report.append({"week": w, "plan": plan_id, "type": "NO_SHEET", "sheet": sheet_name}); continue
            sheet = tr[sheet_name]
            off = (w-first)*WEEK_STRIDE
            base_col = 15 + off
            block_plans = [p for p in plans if first <= onum(p["Woche"]) <= first+9 and v5bool(p.get("Aktiv"))]
            units = sorted({str(p["Einheit"]).strip() for p in block_plans if p.get("Einheit")})
            slots = [u for u in "ABCDEFG" if u in units]
            entries = [p for p in plans if onum(p["Woche"]) == w and v5bool(p.get("Aktiv"))]
            sess = [s for s in sessions if onum(s["Woche"]) == w and norm(s.get("Trainingsplan_ID")) == plan_id]
            completed_by_unit = {}
            for s in sess:
                if str(s.get("Status")) == "ABGESCHLOSSEN":
                    completed_by_unit[str(s.get("Einheit"))] = True
            for p in entries:
                unit = str(p.get("Einheit")); pos = onum(p.get("Position"))
                if unit not in slots or pos is None: continue
                row = STARTS[slots.index(unit)] + 2*(int(pos)-1)
                sets, errors = parse_sets(sheet, row, base_col)
                completed = completed_by_unit.get(unit, False)
                seen = set()
                for item in sets:
                    seen.add(item["setNr"])
                    pre = prefix(w, unit, pos, item["setNr"], p.get("Planposition_ID"))
                    current = [s for s in saetze if v5bool(s.get("Aktiv")) and onum(s.get("Woche")) == w
                               and str(s.get("Einheit")) == unit and onum(s.get("Satz_Nr")) == item["setNr"]
                               and str(s.get("Uebung_ID")) == str(p.get("Uebung_ID")) and same_plan_position(s, p)]
                    if len(current) > 1:
                        dec = ("KONFLIKT", "Mehrere aktive Saetze")
                    elif not current:
                        dec = ("KONFLIKT", "Session abgeschlossen") if completed else ("INSERT", "")
                    else:
                        old = current[0]
                        is_ours = str(old.get("Record_ID") or "").startswith(pre) and str(old.get("Quelle") or "") == SOURCE
                        if vkey(old.get("Gewicht_kg"), old.get("Wiederholungen")) == vkey(item["weight"], item["reps"]):
                            dec = ("IDENTISCH", "")
                        elif not is_ours:
                            dec = ("KONFLIKT", "Abweichender Satz")
                        elif completed:
                            dec = ("KONFLIKT", "Session bereits abgeschlossen")
                        else:
                            dec = ("UPDATE", "")
                    if dec[0] != "IDENTISCH":
                        report.append({"week": w, "plan": plan_id, "unit": unit, "pos": int(pos),
                                       "uebung": p.get("Uebung"), "setNr": item["setNr"], "ref": pre,
                                       "trainer": [item["weight"], item["reps"]], "trainerRow": item["trainerRow"],
                                       "sheet": sheet_name, "decision": dec[0], "reason": dec[1],
                                       "current": [{ "rid": s.get("Record_ID"), "g": s.get("Gewicht_kg"), "w": s.get("Wiederholungen"),
                                                     "quelle": s.get("Quelle"), "aktiv": s.get("Aktiv"), "session": s.get("Session_ID")} for s in current]})
                # removed: aktive TRAINER_V719-Sätze ohne Trainer-Gegenstück
                removed = [s for s in saetze if v5bool(s.get("Aktiv")) and onum(s.get("Woche")) == w
                           and str(s.get("Einheit")) == unit and str(s.get("Uebung_ID")) == str(p.get("Uebung_ID"))
                           and same_plan_position(s, p) and str(s.get("Quelle") or "") == SOURCE
                           and onum(s.get("Satz_Nr")) not in seen]
                for s in removed:
                    report.append({"week": w, "plan": plan_id, "unit": unit, "pos": int(pos), "uebung": p.get("Uebung"),
                                   "setNr": int(onum(s.get("Satz_Nr"))), "ref": prefix(w, unit, pos, int(onum(s.get("Satz_Nr"))), p.get("Planposition_ID")),
                                   "trainer": None, "decision": "KONFLIKT", "reason": "Trainer-WDH geleert",
                                   "current": [{"rid": s.get("Record_ID"), "g": s.get("Gewicht_kg"), "w": s.get("Wiederholungen"),
                                                "quelle": s.get("Quelle"), "aktiv": s.get("Aktiv"), "session": s.get("Session_ID")}]})
    return report

def fix():
    import shutil, os
    backup = STAGE + ".bak-prefix"
    if not os.path.exists(backup):
        shutil.copy2(STAGE, backup)
        print("BACKUP:", backup)
    rep = analyze()
    st = load_stage()
    plans_all = st["Trainingsplan_Coach"]
    sessions = st["Trainingssessions"]
    wb = openpyxl.load_workbook(STAGE)
    ws = wb["Trainingssaetze"]
    hdr = [c.value for c in ws[1]]
    col = {h: i+1 for i, h in enumerate(hdr)}
    # map Record_ID -> excel row
    rid_row = {}
    for r in range(2, ws.max_row+1):
        v = ws.cell(row=r, column=col["Record_ID"]).value
        if v: rid_row[str(v)] = r
    added, updated, deactivated = 0, 0, 0
    for r in rep:
        if r["decision"] == "INSERT":
            continue  # nicht blockierend, Sync uebernimmt
        plan = next(p for p in plans_all if onum(p["Woche"]) == r["week"]
                    and norm(p["Trainingsplan_ID"]) == r["plan"]
                    and str(p.get("Einheit")) == r["unit"] and onum(p.get("Position")) == r["pos"])
        sess = next((s for s in sessions if onum(s["Woche"]) == r["week"]
                     and str(s.get("Einheit")) == r["unit"]
                     and norm(s.get("Trainingsplan_ID")) == r["plan"]), None)
        cur = r.get("current") or []
        if r["reason"] in ("Session abgeschlossen",) and not cur:
            # neuen aktiven Satz anlegen -> wird beim naechsten Lauf IDENTISCH
            g, w = r["trainer"]
            vol = round(float(g)*float(w), 2) if g is not None else ""
            row = [r["ref"]+str(uuid.uuid4()), sess.get("Beginn") if sess else datetime.datetime(2026, 11, 24),
                   r["week"], r["unit"], plan.get("Uebung_ID"), plan.get("Uebung"), plan.get("Muskelgruppe"),
                   r["setNr"], g, w, "", "", SOURCE, "TATSAECHLICH_ERFASST",
                   "GEWICHT_LEER_ODER_KOERPERGEWICHT" if g is None else "", True, vol,
                   r["pos"], sess.get("Session_ID") if sess else "", plan.get("Planposition_ID"),
                   norm(r["plan"])]
            ws.append(row)
            added += 1
        elif cur:
            rid = cur[0]["rid"]
            xr = rid_row.get(rid)
            if not xr:
                print("UEBERSPRUNGEN (rid nicht gefunden):", rid); continue
            if r["reason"] == "Trainer-WDH geleert":
                ws.cell(row=xr, column=col["Aktiv"]).value = False
                deactivated += 1
            else:
                g, w = r["trainer"]
                ws.cell(row=xr, column=col["Gewicht_kg"]).value = g
                ws.cell(row=xr, column=col["Wiederholungen"]).value = w
                ws.cell(row=xr, column=col["Volumen_kg"]).value = round(float(g)*float(w), 2) if g is not None else ""
                if g is None:
                    ws.cell(row=xr, column=col["Qualitaetsflags"]).value = "GEWICHT_LEER_ODER_KOERPERGEWICHT"
                updated += 1
    wb.save(STAGE)
    print(f"FIX APPLIED: added={added} updated={updated} deactivated={deactivated}")

if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "fix":
        fix()
    else:
        rep = analyze()
        print(f"ABWEICHUNGEN GESAMT: {len(rep)}")
        for r in rep:
            print(json.dumps(r, ensure_ascii=False, default=str))
