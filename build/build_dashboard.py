#!/usr/bin/env python3
"""Build the public Corrections Foundation membership dashboard.

Usage:
  python3 build_dashboard.py "Corrections Foundation Summary 20261211.xlsx"
      Reads a new membership export, saves a snapshot (employees and members
      only; the deduction column is never read), and rebuilds dashboard.html.
  python3 build_dashboard.py
      Rebuilds dashboard.html from the snapshots already saved.

The as-of date is taken from the 8 digits in the file name (YYYYMMDD), or pass
--date YYYY-MM-DD.
"""
import csv, json, re, sys, os, glob, argparse
from collections import OrderedDict

HERE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(HERE, "data")
SNAP = os.path.join(DATA, "snapshots")
NEON = os.path.join(DATA, "neon_members")  # weekly member counts from Neon CRM, saved by neon_sync.py
MIN_SHOW = 0  # floor removed Dec 22, 2026 (user): every site is shown on its own

def read_export(path):
    import openpyxl
    ws = openpyxl.load_workbook(path, data_only=True, read_only=True).active
    out, section = {}, None
    hdr = None
    for row in ws.iter_rows(values_only=True):
        if hdr is None:
            hdr = [str(c or "").strip() for c in row]
            continue
        rec = dict(zip(hdr, row))
        sec = str(rec.get("srvCtr") or "").strip()
        loc = str(rec.get("newLoc") or "").strip()
        if sec:
            section = sec
        if not loc or loc.lower() == "subtotal" or section == "TOTAL":
            continue
        emp = int(rec.get("numEmps") or 0)
        mem = int(rec.get("numDeducts") or 0)  # members = employees with a deduction
        key = f"{section}|{loc}"
        e, m = out.get(key, (0, 0))
        out[key] = (e + emp, m + mem)
    return out

def load_locations():
    with open(os.path.join(DATA, "locations.csv"), newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))

NICE = {"SECURITY & INST MGMT.": "Security and Institutional Management", "OFFICE OF INFORMATION TECHNOLOGY": "Information Technology"}
def nice(s):
    if s in NICE: return NICE[s]
    w = [x.capitalize() if i == 0 or x.lower() not in ("of", "and", "the") else x.lower() for i, x in enumerate(s.replace("&", "and").split())]
    return " ".join(w).replace("'S", "'s")

def slug(s):
    return re.sub(r"[^a-z0-9]+", "-", s.lower()).strip("-")

# Neon has these offices under one code (7000). neon_sync.py splits them by loc3, or saves one combined
# count under this name when loc3 is missing; then their employees are combined too
SECRETARY = "SECRETARY'S OFFICE, INSPECTOR GENERAL, AND GENERAL COUNSEL"
SECRETARY_PARTS = ("SECRETARY'S OFFICE", "CHIEF OF STAFF OFFICE", "INSPECTOR GENERAL", "GENERAL COUNSEL")

def load_neon_members():
    return {os.path.basename(p)[:-5]: json.load(open(p)) for p in sorted(glob.glob(os.path.join(NEON, "*.json")))}

def add_neon(snapshots, neon):
    """Combine the two sources. Members come from Neon from its first count on; from then, state exports
    supply only employees. Returns the snapshots to show and the export date behind each one."""
    if not neon: return snapshots, {d: d for d in snapshots}
    first, last = min(neon), max(neon)
    shown = {d: v for d, v in snapshots.items() if d < first}
    used = {d: d for d in shown}
    for d in neon:
        # the newest count always uses the newest export, even one uploaded a few days later
        src = max((x for x in snapshots if x <= d or d == last), default=min(snapshots))
        shown[d], used[d] = {k: (e, 0) for k, (e, m) in snapshots[src].items()}, src
    return shown, used

def build(snapshots, neon=None):
    neon = neon or {}
    snapshots, emp_dates = add_neon(snapshots, neon)
    locs = load_locations()
    bykey = {l["export_key"]: l for l in locs}
    dates = sorted(snapshots)
    sites = OrderedDict()   # id -> site record
    central = OrderedDict() # dept -> series
    warnings = []

    def site_for(l):
        sid = slug(l["name"])
        if sid not in sites:
            sites[sid] = {"id": sid, "name": l["name"], "type": l["type"], "region": l["region"],
                          "circuit": int(l["circuit"]) if l["circuit"] else None,
                          "county": l["county"], "lat": float(l["lat"]), "lng": float(l["lng"]),
                          "address": l["address"], "note": l["note"], "series": {}, "merged": False}
        return sites[sid]

    # every location gets a map point, even when it has no staff in the export
    for l in locs:
        if l["type"] not in ("Central Office", "History-only site"):
            site_for(l)
    co = site_for(bykey["CENTRAL OFFICE|*"])

    for d in dates:
        snap = snapshots[d]
        for key, (e, m) in snap.items():
            sec, loc = key.split("|", 1)
            if sec == "CENTRAL OFFICE":
                if d in neon and SECRETARY in neon[d]["central"] and loc in SECRETARY_PARTS: loc = SECRETARY
                c = central.setdefault(nice(loc), {}).setdefault(d, [0, 0]); c[0] += e; c[1] += m
                s = co
            elif key in bykey:
                s = site_for(bykey[key])
            else:
                warnings.append(f"{d}: '{loc}' under '{sec}' is not in locations.csv; counted in region totals only")
                reg = sec.replace(" CC", "")
                s = sites.setdefault("unmapped-" + slug(sec), {"id": "unmapped-" + slug(sec), "name": f"Other {sec.title()} staff",
                    "type": "Unmapped", "region": reg, "circuit": None, "county": "", "lat": None, "lng": None,
                    "address": "", "note": "", "series": {}, "merged": False})
            a = s["series"].setdefault(d, [0, 0]); a[0] += e; a[1] += m

        if d in neon:
            for sid, n in neon[d]["sites"].items(): sites[sid]["series"].setdefault(d, [0, 0])[1] += n
            for dept, n in neon[d]["central"].items():
                co["series"].setdefault(d, [0, 0])[1] += n
                if dept: central.setdefault(nice(dept), {}).setdefault(d, [0, 0])[1] += n

    # privacy: fold small sites (latest snapshot) into their region office
    latest = dates[-1]
    for s in list(sites.values()):
        if s["type"] in ("Institution",) and s["series"].get(latest, [0, 0])[0] < MIN_SHOW:
            office = sites.get(slug(f"{s['region']} Office"))
            for d, (e, m) in s["series"].items():
                a = office["series"].setdefault(d, [0, 0]); a[0] += e; a[1] += m
            s["series"] = {}; s["merged"] = True
            s["note"] = (s["note"] + "; " if s["note"] else "") + f"Staff here are counted with the {s['region']} Office"
            office["note"] = "Includes staff at contract-operated facilities in the region"
    small = [k for k, v in central.items() if v.get(latest, [0, 0])[0] < MIN_SHOW]
    if small:
        host = "Secretary's Office"
        tgt = central.setdefault(host, {})
        for k in small:
            for d, (e, m) in central.pop(k).items():
                a = tgt.setdefault(d, [0, 0]); a[0] += e; a[1] += m
        central[host + " and executive staff"] = central.pop(host)

    hist = [{"id": slug(l["name"]), "name": l["name"], "type": l["type"], "region": l["region"], "circuit": None,
             "county": l["county"], "lat": float(l["lat"]), "lng": float(l["lng"]), "address": l["address"],
             "note": l["note"], "closed": l.get("closed", ""), "series": {}, "merged": False}
            for l in locs if l["type"] == "History-only site"]
    return {"dates": dates, "sites": list(sites.values()), "history_sites": hist,
            "central": [{"name": k, "series": v} for k, v in sorted(central.items())],
            "source": "neon" if neon else "export", "employeesAsOf": emp_dates[latest], "neonFrom": min(neon) if neon else None,
            "noLocation": [neon[d]["noLocation"] if d in neon else 0 for d in dates],
            "noDepartment": neon[latest]["central"].get("", 0) if latest in neon else 0,
            "minShow": MIN_SHOW}, warnings


EAP_MIN = 1  # floor removed Dec 22, 2026 (user): every location with an assist is shown
ROMAN = {"1": "I", "2": "II", "3": "III", "4": "IV"}

def read_eap(path):
    """Aggregate an EAP payment export into counts and dollars per place. Nothing personal is kept."""
    import openpyxl
    from datetime import datetime
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = wb["export"] if "export" in wb.sheetnames else wb.worksheets[0]
    rows = [r for r in list(ws.iter_rows(values_only=True))[1:] if r and any(v not in (None, "") for v in r)]
    clean = lambda v: "" if v is None or str(v).strip() in ("0", "#VALUE!", "None") else str(v).strip()
    roster = {}  # Account ID -> (region, location 1, location 2), used only for payments missing a region
    if "Sheet1" in wb.sheetnames:
        for r in list(wb["Sheet1"].iter_rows(values_only=True))[1:]:
            if r and r[0] is not None and len(r) > 7: roster[r[0]] = (r[5], r[6], r[7])
    recs = []
    for r in rows:
        typ = "dr" if str(r[5]).strip().lower().startswith("disaster") else "ea"
        amt = float(str(r[4]).replace(",", "").replace("$", "") or 0)
        try: day = datetime.strptime(str(r[1])[:10], "%m/%d/%Y").date().isoformat()
        except ValueError: day = None
        reg, l1, l2 = clean(r[6]), clean(r[7]), clean(r[8])
        if not reg and r[0] in roster:
            reg, l1, l2 = (clean(x) for x in roster[r[0]])
        recs.append((day, eap_place_key(reg, l1, l2), typ, amt))
    return aggregate_eap(recs)

def eap_place_key(reg, l1, l2):
    """Map an employee's region, location 1, and location 2 (as Neon CRM stores them) to a dashboard place."""
    reg, l1, l2 = (str(x or "").strip() for x in (reg, l1, l2))
    if not reg or "UNKNOWN" in reg.upper() or reg[0] not in "01234" and "CENTRAL" not in reg.upper():
        return "UNKNOWN"  # "Unknown" or unreadable regions count in the statewide total only (user, Dec 29)
    if "CENTRAL" in reg.upper() or reg.startswith("0"):
        return "CENTRAL OFFICE|" + (l2 or "Unspecified")
    n = ROMAN.get(reg[0], "?")
    if "COMM" in reg.upper():
        m = re.match(r"CIRC\.?\s*(\d+)", l2.upper())
        return f"REGION {n} CC|" + (f"CIRC.{int(m[1]):02d}" if m else "OFFICE")
    return f"REGION {n}|" + ("OFFICE" if re.fullmatch(r"7009\d+", l1) else l1)

def aggregate_eap(recs):
    """Totals per place (all time, fiscal year, months, days) from (day, place, type, amount) records."""
    places, dates, fy_places = {}, [d for d, *_ in recs if d], {}
    for day, key, typ, amt in recs:
        a = places.setdefault(key, {"ea": [0, 0.0], "dr": [0, 0.0]})
        a[typ][0] += 1; a[typ][1] += amt
    last = max(dates) if dates else None
    fy = None
    if last:  # Florida fiscal year runs July 1 to June 30
        y, m = int(last[:4]), int(last[5:7])
        start = y if m >= 7 else y - 1
        fy = {"label": f"FY {start}-{str(start + 1)[2:]}", "from": f"{start}-07-01", "to": last}
        for day, key, typ, amt in recs:
            if day and day >= fy["from"]:
                a = fy_places.setdefault(key, {"ea": [0, 0.0], "dr": [0, 0.0]})
                a[typ][0] += 1; a[typ][1] += amt
        fy["places"] = fy_places
        # same span one year earlier, only when the export reaches back to the prior fiscal year's start
        pstart, pend = f"{start - 1}-07-01", f"{int(last[:4]) - 1}{last[4:]}"
        if min(dates) <= pstart:
            pp = {}
            for day, key, typ, amt in recs:
                if day and pstart <= day <= pend:
                    a = pp.setdefault(key, {"ea": [0, 0.0], "dr": [0, 0.0]})
                    a[typ][0] += 1; a[typ][1] += amt
            fy["prior"] = {"label": f"FY {start - 1}-{str(start)[2:]}", "from": pstart, "to": pend, "places": pp}
    months, place_months, place_days = {}, {}, {}
    for day, key, typ, amt in recs:
        if day:
            a = months.setdefault(day[:7], {"ea": [0, 0.0], "dr": [0, 0.0]})
            a[typ][0] += 1; a[typ][1] += amt
            a = place_months.setdefault(key, {}).setdefault(day[:7], {"ea": [0, 0.0], "dr": [0, 0.0]})
            a[typ][0] += 1; a[typ][1] += amt
            a = place_days.setdefault(key, {}).setdefault(day, {"ea": [0, 0.0], "dr": [0, 0.0]})
            a[typ][0] += 1; a[typ][1] += amt
    return {"from": min(dates) if dates else None, "to": last, "places": places, "fy": fy, "months": months,
            "place_months": place_months, "place_days": place_days}

def summarize_eap(place_days, last=None):
    """Totals per place for all time, the current fiscal year, the same span of the prior year,
    and month by month, from day-by-place totals."""
    z = lambda: {"ea": [0, 0.0], "dr": [0, 0.0]}
    def add(dst, v):
        for t in ("ea", "dr"): dst[t][0] += v[t][0]; dst[t][1] += v[t][1]
    days = sorted({d for v in place_days.values() for d in v})
    if not days: return None
    last = last or days[-1]
    y, m = int(last[:4]), int(last[5:7]); start = y if m >= 7 else y - 1
    fy = {"label": f"FY {start}-{str(start + 1)[2:]}", "from": f"{start}-07-01", "to": last, "places": {}}
    pstart, pend = f"{start - 1}-07-01", f"{int(last[:4]) - 1}{last[4:]}"
    prior = {"label": f"FY {start - 1}-{str(start)[2:]}", "from": pstart, "to": pend, "places": {}}
    places, months, place_months = {}, {}, {}
    for key, dd in place_days.items():
        for d, v in dd.items():
            add(places.setdefault(key, z()), v)
            add(months.setdefault(d[:7], z()), v)
            add(place_months.setdefault(key, {}).setdefault(d[:7], z()), v)
            if d >= fy["from"]: add(fy["places"].setdefault(key, z()), v)
            if pstart <= d <= pend: add(prior["places"].setdefault(key, z()), v)
    if days[0] <= pstart: fy["prior"] = prior
    return {"from": days[0], "to": last, "places": places, "fy": fy, "months": months, "place_months": place_months}

def combined_eap(eap_path):
    """The saved EAP export totals plus the QuickBooks history (data/eap_history.json), if present.
    The history was already de-duplicated against the export when it was imported."""
    eap = json.load(open(eap_path))
    hp = os.path.join(DATA, "eap_history.json")
    if not os.path.exists(hp) or not eap.get("place_days"):
        return eap
    hist = json.load(open(hp))
    pdays = {}
    for src in (hist["place_days"], eap["place_days"]):
        for key, dd in src.items():
            for d, v in dd.items():
                a = pdays.setdefault(key, {}).setdefault(d, {"ea": [0, 0.0], "dr": [0, 0.0]})
                for t in ("ea", "dr"): a[t][0] += v[t][0]; a[t][1] += v[t][1]
    out = summarize_eap(pdays, eap["to"])
    out["history_to"] = hist["to"]
    return out

def build_eap(eap, sites):
    sites = sites + [h for h in HIST_SITES if h["id"] not in {s["id"] for s in sites}]
    """Map EAP places onto dashboard sites and apply the privacy floor, for all time and the current fiscal year."""
    out, unm = build_eap_part(eap["places"], sites)
    out.update({"from": eap["from"], "to": eap["to"], "min": EAP_MIN})
    if eap.get("fy"):
        fy, _ = build_eap_part(eap["fy"]["places"], sites)
        fy.update({k: eap["fy"][k] for k in ("label", "from", "to")})
        if eap["fy"].get("prior"):
            pr, _ = build_eap_part(eap["fy"]["prior"]["places"], sites)
            pr.update({k: eap["fy"]["prior"][k] for k in ("label", "from", "to")})
            fy["prior"] = pr
        out["fy"] = fy
    out["months"] = eap.get("months", {})
    if eap.get("history_to"): out["historyTo"] = eap["history_to"]
    return out, unm

def build_eap_part(places, sites):
    locs = load_locations()
    by_key = {}
    for l in locs:
        sec, loc = l["export_key"].split("|", 1)
        sid = slug(l["name"])
        if l["type"] == "Community Corrections":
            m = re.match(r"CIRC\.(\d+)", loc); by_key[f"{sec}|CIRC.{int(m[1]):02d}"] = sid
        elif l["type"] == "CC regional office":
            by_key[f"{sec}|OFFICE"] = sid
        elif l["type"] == "Regional office":
            by_key[f"{sec}|OFFICE"] = sid
        elif sec != "CENTRAL OFFICE":
            by_key[l["export_key"]] = sid
    co_id = slug([l["name"] for l in locs if l["export_key"] == "CENTRAL OFFICE|*"][0])
    grp = lambda sid: next(s for s in sites if s["id"] == sid)
    raw, bureaus, unknown, unmapped = {}, {}, {"ea": [0, 0.0], "dr": [0, 0.0]}, []
    add = lambda a, b: [a[0] + b[0], a[1] + b[1]]
    for key, v in places.items():
        if key == "UNKNOWN":
            unknown = v; continue
        if key.startswith("CENTRAL OFFICE|"):
            bureaus[key.split("|", 1)[1]] = v; sid = co_id
        else:
            sid = by_key.get(key)
            if not sid:
                unmapped.append(key)
                sec = key.split("|")[0]
                sid = by_key.get(sec + "|OFFICE")
            if not any(x["id"] == sid for x in sites):  # nowhere to place it: statewide total only
                for t in ("ea", "dr"): unknown = {**unknown, t: add(unknown[t], v[t])}
                continue
        r = raw.setdefault(sid, {"ea": [0, 0.0], "dr": [0, 0.0]})
        r["ea"] = add(r["ea"], v["ea"]); r["dr"] = add(r["dr"], v["dr"])
    # groups: (kind, region) -> list of site ids
    kind = lambda s: "cc" if s["type"] in ("Community Corrections", "CC regional office") else "co" if s["type"] == "Central Office" else "inst"
    groups = {}
    for sid, v in raw.items():
        s = grp(sid); g = (kind(s), "" if kind(s) == "co" else s["region"])
        groups.setdefault(g, []).append(sid)
    out_sites, regions = {}, []
    for (k, reg), ids in groups.items():
        n = lambda i: raw[i]["ea"][0] + raw[i]["dr"][0]
        small = [i for i in ids if n(i) < EAP_MIN]
        big = sorted([i for i in ids if n(i) >= EAP_MIN], key=n)
        if len(small) == 1 and big:  # never leave a single small site recoverable by subtraction
            small.append(big.pop(0))
        tot = {"ea": [0, 0.0], "dr": [0, 0.0]}
        for i in ids:
            tot["ea"] = add(tot["ea"], raw[i]["ea"]); tot["dr"] = add(tot["dr"], raw[i]["dr"])
        for i in big: out_sites[i] = raw[i]
        for i in small: out_sites[i] = {"small": True}
        regions.append({"g": k, "region": reg, **tot, "smallSites": len(small)})
    # Central Office bureaus with the same floor
    bsmall = [b for b, v in bureaus.items() if v["ea"][0] + v["dr"][0] < EAP_MIN]
    bshow = {b: v for b, v in bureaus.items() if b not in bsmall}
    if len(bsmall) == 1 and bshow:
        b = min(bshow, key=lambda x: bshow[x]["ea"][0] + bshow[x]["dr"][0]); bsmall.append(b); bshow.pop(b)
    other = {"ea": [0, 0.0], "dr": [0, 0.0]}
    for b in bsmall:
        other["ea"] = add(other["ea"], bureaus[b]["ea"]); other["dr"] = add(other["dr"], bureaus[b]["dr"])
    blist = [{"name": BUREAU.get(b, nice(b)), **v} for b, v in bshow.items()]
    if bsmall: blist.append({"name": f"Other bureaus ({len(bsmall)}, fewer than {EAP_MIN} assists each)", **other})
    return {"sites": out_sites, "regions": regions, "bureaus": blist, "unknown": unknown}, unmapped

def combined_place_days(eap_path):
    """Day-by-place totals from the QuickBooks history plus the current (Neon) payments."""
    eap = json.load(open(eap_path))
    hp = os.path.join(DATA, "eap_history.json")
    srcs = [eap.get("place_days") or {}] + ([json.load(open(hp))["place_days"]] if os.path.exists(hp) else [])
    pdays = {}
    for src in srcs:
        for key, dd in src.items():
            for d, v in dd.items():
                a = pdays.setdefault(key, {}).setdefault(d, {"ea": [0, 0.0], "dr": [0, 0.0]})
                for t in ("ea", "dr"): a[t][0] += v[t][0]; a[t][1] += v[t][1]
    return pdays

RECENT_DAYS = 30

def build_recent(eap_path, sites, end=None):
    """Assistance in the last 30 days, ending today (Eastern time), with the same 5-assist floor per site."""
    from datetime import date, datetime, timedelta
    if end is None:
        try:
            from zoneinfo import ZoneInfo
            end = datetime.now(ZoneInfo("America/New_York")).date()
        except Exception:
            end = date.today()
    elif isinstance(end, str):
        end = date.fromisoformat(end)
    start = end - timedelta(days=RECENT_DAYS - 1)
    s0, e0 = start.isoformat(), end.isoformat()
    pdays = combined_place_days(eap_path)
    z = lambda: {"ea": [0, 0.0], "dr": [0, 0.0]}
    places, days = {}, {}
    for key, dd in pdays.items():
        for d, v in dd.items():
            if s0 <= d <= e0:
                for dst in (places.setdefault(key, z()), days.setdefault(d, z())):
                    for t in ("ea", "dr"): dst[t][0] += v[t][0]; dst[t][1] += v[t][1]
    part, _ = build_eap_part(places, sites)
    kind = lambda s: "cc" if s["type"] in ("Community Corrections", "CC regional office") else "co" if s["type"] == "Central Office" else "inst"
    byid = {x["id"]: x for x in sites}
    shown = [{"id": i, "name": byid[i]["name"], "g": kind(byid[i]), "region": byid[i]["region"],
              "lat": byid[i]["lat"], "lng": byid[i]["lng"], "ea": v["ea"], "dr": v["dr"]}
             for i, v in part["sites"].items() if not v.get("small") and byid[i]["lat"] is not None]
    state = z()
    for v in places.values():
        for t in ("ea", "dr"): state[t][0] += v[t][0]; state[t][1] += v[t][1]
    latest = max((d for dd in pdays.values() for d in dd if d <= e0), default=None)
    allpts = [{"lat": x["lat"], "lng": x["lng"]} for x in sites if x["lat"] is not None and x.get("type") != "History-only site"]
    daylist = []
    for i in range(RECENT_DAYS):
        d = (start + timedelta(days=i)).isoformat(); v = days.get(d, z())
        daylist.append({"d": d, "ea": v["ea"], "dr": v["dr"]})
    return {"from": s0, "to": e0, "latest": latest, "min": EAP_MIN, "state": state, "sites": shown,
            "regions": part["regions"], "unknown": part["unknown"], "days": daylist, "all": allpts}

def build_new_members(path, sites):
    """Top 5 locations for new members (first joined in the last 30 days), for each Central Office
    division list and each region, with institutions and Community Corrections kept separate."""
    nm = json.load(open(path))
    locs = load_locations()
    by_key = {}
    for l in locs:
        sec, loc = l["export_key"].split("|", 1)
        sid = slug(l["name"])
        if l["type"] == "Community Corrections":
            m = re.match(r"CIRC\.(\d+)", loc); by_key[f"{sec}|CIRC.{int(m[1]):02d}"] = sid
        elif l["type"] in ("CC regional office", "Regional office"):
            by_key[f"{sec}|OFFICE"] = sid
        elif sec != "CENTRAL OFFICE":
            by_key[l["export_key"]] = sid
    byid = {x["id"]: x for x in sites}
    kind = lambda x: "cc" if x["type"] in ("Community Corrections", "CC regional office") else "co" if x["type"] == "Central Office" else "inst"
    groups, unknown = {}, 0
    for key, n in nm["places"].items():
        if key == "UNKNOWN": unknown += n; continue
        if key.startswith("CENTRAL OFFICE|"):
            b = key.split("|", 1)[1]
            name = BUREAU.get(b, nice(b)) if b != "Unspecified" else "Division not recorded"
            groups.setdefault(("co", ""), {}).setdefault((None, name), 0)
            groups[("co", "")][(None, name)] += n; continue
        sid = by_key.get(key) or by_key.get(key.split("|")[0] + "|OFFICE")
        x = byid.get(sid)
        if not x: unknown += n; continue
        g = (kind(x), x["region"])
        k = (None if x.get("merged") else sid, x["name"])
        groups.setdefault(g, {}).setdefault(k, 0); groups[g][k] += n
    out = []
    for g, reg in [("co", "")] + [(g, f"Region {r}") for g in ("inst", "cc") for r in ("I", "II", "III", "IV")]:
        d = groups.get((g, reg), {})
        top = sorted(d.items(), key=lambda kv: (-kv[1], kv[0][1]))[:5]
        out.append({"g": g, "region": reg, "total": sum(d.values()),
                    "top": [{"id": i, "name": nmn, "n": c} for (i, nmn), c in top]})
    return {"from": nm["from"], "to": nm["to"], "total": sum(nm["places"].values()), "unknown": unknown, "groups": out}

SITE_URL = "https://map.correctionsfoundation.org/"
ACCESS_UPDATED = "2026-12-27"  # keep in step with the date shown on the accessibility statement
PAGE_SCHEMA = {  # page file -> (name, breadcrumb name, description, datasets it shows)
    "": ("Corrections Foundation Membership and Employee Assistance Map", "Membership map",
         "Interactive map of Corrections Foundation membership and employee assistance across Florida Department of Corrections institutions, Community Corrections circuits, and Central Office.",
         ("membership", "assistance")),
    "membership.html": ("Corrections Foundation Membership Over Time", "Membership over time",
         "Corrections Foundation membership at each count, statewide and for every Florida Department of Corrections region, institution, Community Corrections circuit, and Central Office.",
         ("membership",)),
    "growth.html": ("How Corrections Foundation Employee Assistance Has Grown", "Employee assistance growth",
         "Year-by-year running totals since 1999 of Corrections Foundation employee assistance at each Florida Department of Corrections location.",
         ("assistance",)),
    "recent.html": ("Employee Assistance in the Last 30 Days", "Last 30 days",
         "Rolling 30-day totals of Corrections Foundation employee assistance and disaster relief at Florida Department of Corrections locations.",
         ("assistance",)),
    "accessibility.html": ("Accessibility statement", "Accessibility statement",
         "Accessibility statement for the Corrections Foundation membership and employee assistance map: our WCAG 2.2 AA goal, what we tested, known limits, and how to get help.",
         ()),
}

def page_schema(page, member_dates, eap=None):
    """schema.org JSON-LD for one page. Every fact in it also appears on the pages themselves."""
    name, crumb, desc, shows = PAGE_SCHEMA[page]
    url, org, site = SITE_URL + page, {"@id": "https://www.correctionsfoundation.org/#organization"}, {"@id": SITE_URL + "#website"}
    florida = {"@type": "State", "name": "Florida", "containedInPlace": {"@type": "Country", "name": "United States"}}
    var = lambda n, u: {"@type": "PropertyValue", "name": n, "unitText": u}
    datasets = {"membership": {"@type": "Dataset", "@id": SITE_URL + "membership.html#dataset",
        "name": "Corrections Foundation membership by Florida Department of Corrections location",
        "description": "Number of Corrections Foundation members and Florida Department of Corrections employees at each count, for every institution, Community Corrections circuit, region, and Central Office. Totals only; no names are published.",
        "url": SITE_URL + "membership.html", "temporalCoverage": f"{member_dates[0]}/{member_dates[-1]}", "dateModified": member_dates[-1],
        "variableMeasured": [var("Foundation members", "people"), var("Employees", "people"), var("Share of employees who are members", "percent")]}}
    if eap:
        datasets["assistance"] = {"@type": "Dataset", "@id": SITE_URL + "growth.html#dataset",
            "name": "Corrections Foundation employee assistance by Florida Department of Corrections location",
            "description": "Number and dollar total of employee assistance and disaster relief payments made by the Corrections Foundation, by institution, Community Corrections circuit, region, and Central Office. Totals only; no names or reasons are published.",
            "url": SITE_URL + "growth.html", "temporalCoverage": f"{eap['from']}/{eap['to']}", "dateModified": eap["to"],
            "variableMeasured": [var("Assists", "payments"), var("Assistance paid", "US dollars")]}
    sets = [{**datasets[k], "creator": org, "publisher": org, "spatialCoverage": florida, "isAccessibleForFree": True, "inLanguage": "en-US"} for k in shows if k in datasets]
    webpage = {"@type": "WebPage", "@id": url + "#webpage", "url": url, "name": name, "description": desc, "inLanguage": "en-US",
               "isPartOf": site, "publisher": org, "dateModified": max((d["dateModified"] for d in sets), default=ACCESS_UPDATED),
               "primaryImageOfPage": {"@type": "ImageObject", "url": SITE_URL + "og-image.png", "width": 1200, "height": 630}}
    if sets: webpage["mainEntity"] = [{"@id": d["@id"]} for d in sets]
    graph = [{"@type": "NGO", **org, "name": "Corrections Foundation", "legalName": "Corrections Foundation, Inc.",
              "url": "https://www.correctionsfoundation.org/", "foundingDate": "1996", "taxID": "59-3440417", "nonprofitStatus": "Nonprofit501c3",
              "areaServed": florida, "logo": {"@type": "ImageObject", "url": SITE_URL + "logo.png", "width": 180, "height": 180}},
             {"@type": "WebSite", **site, "url": SITE_URL, "name": "Corrections Foundation Membership and Employee Assistance Map", "publisher": org, "inLanguage": "en-US"},
             webpage]
    # the same trail as the breadcrumbs shown at the top of each page
    trail = [("Corrections Foundation", "https://www.correctionsfoundation.org/"), (PAGE_SCHEMA[""][1], SITE_URL)] + ([(crumb, url)] if page else [])
    webpage["breadcrumb"] = {"@id": url + "#breadcrumb"}
    graph.append({"@type": "BreadcrumbList", "@id": url + "#breadcrumb", "itemListElement": [
        {"@type": "ListItem", "position": i, "name": n, "item": u} for i, (n, u) in enumerate(trail, 1)]})
    return json.dumps({"@context": "https://schema.org", "@graph": graph + sets}, separators=(",", ":"), ensure_ascii=False).replace("</", "<\\/")

def build_growth(eap, sites):
    """Running EAP totals per site, month by month, with the same privacy floor applied at every month.
    Sites hidden in the all-time view stay hidden here at every month."""
    # Fiscal years (July to June) for the history, then quarters for the current fiscal year.
    cur_fy = int((eap.get("fy") or {}).get("from", "9999")[:4])
    def q(m):
        y, mo = int(m[:4]), int(m[5:7]); fy = y if mo >= 7 else y - 1
        if fy >= cur_fy: return f"{fy + 1}-Q{((mo - 7) % 12) // 3 + 1}"  # FY ending year, fiscal quarter
        return f"{fy + 1}-FY"
    pm = {k: {} for k in (eap.get("place_months") or {})}
    for k, mm in (eap.get("place_months") or {}).items():  # roll months up into fiscal years / quarters
        for m, v in mm.items():
            a = pm[k].setdefault(q(m), {"ea": [0, 0.0], "dr": [0, 0.0]})
            for t in ("ea", "dr"): a[t][0] += v[t][0]; a[t][1] += v[t][1]
    months = sorted({q(m) for m in eap.get("months", {})})
    if not months: return None
    final, _ = build_eap_part(eap["places"], sites)
    shown = {i for i, v in final["sites"].items() if not v.get("small")}
    cum, series, state, groups = {}, {i: [] for i in shown}, [], {"inst": [], "cc": [], "co": []}
    state_dr, groups_dr = [], {"inst": [], "cc": [], "co": []}  # the disaster relief part of the same totals
    for m in months:
        for key, mm in pm.items():
            if m in mm:
                c = cum.setdefault(key, {"ea": [0, 0.0], "dr": [0, 0.0]})
                for t in ("ea", "dr"):
                    c[t][0] += mm[m][t][0]; c[t][1] += mm[m][t][1]
        part, _ = build_eap_part(cum, sites)
        for i in shown:
            v = part["sites"].get(i)
            series[i].append(None if not v or v.get("small") else [v["ea"][0] + v["dr"][0], round(v["ea"][1] + v["dr"][1])])
        g = {"inst": [0, 0], "cc": [0, 0], "co": [0, 0]}; gd = {"inst": [0, 0], "cc": [0, 0], "co": [0, 0]}
        for r in part["regions"]:
            g[r["g"]][0] += r["ea"][0] + r["dr"][0]; g[r["g"]][1] += r["ea"][1] + r["dr"][1]
            gd[r["g"]][0] += r["dr"][0]; gd[r["g"]][1] += r["dr"][1]
        for k in g: groups[k].append([g[k][0], round(g[k][1])]); groups_dr[k].append([gd[k][0], round(gd[k][1])])
        u = part["unknown"]
        state.append([sum(x[0] for x in g.values()) + u["ea"][0] + u["dr"][0], round(sum(x[1] for x in g.values()) + u["ea"][1] + u["dr"][1])])
        state_dr.append([sum(x[0] for x in gd.values()) + u["dr"][0], round(sum(x[1] for x in gd.values()) + u["dr"][1])])
    kind = lambda s: "cc" if s["type"] in ("Community Corrections", "CC regional office") else "co" if s["type"] == "Central Office" else "inst"
    out = [{"id": s["id"], "name": s["name"], "g": kind(s), "region": s["region"], "lat": s["lat"], "lng": s["lng"], "s": series[s["id"]],
            **({"closed": s["closed"]} if s.get("closed") else {}), **({"note": s["note"]} if s.get("type") == "History-only site" else {})}
           for s in sites if s["id"] in shown and s["lat"] is not None]
    allpts = [{"lat": s["lat"], "lng": s["lng"]} for s in sites if s["lat"] is not None and s.get("type") != "History-only site"]
    MN = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"]
    periods = []
    for k in months:
        fye = int(k[:4]); fyl = f"FY {fye - 1}–{str(fye)[2:]}"
        if k.endswith("FY"):
            periods.append({"k": k, "fy": fye, "q": 0, "short": f"FY {str(fye)[2:]}", "label": fyl, "end": f"June {fye}"})
        else:
            n = int(k[-1]); m0 = (6 + 3 * (n - 1)) % 12; yy = fye - 1 if n <= 2 else fye
            periods.append({"k": k, "fy": fye, "q": n, "short": f"Q{n} FY {str(fye)[2:]}", "label": f"{MN[m0][:3]}–{MN[m0 + 2][:3]} {yy} ({fyl} Q{n})", "end": f"{MN[m0 + 2]} {yy}"})
    return {"months": months, "periods": periods, "from": eap["from"], "to": eap["to"], "min": EAP_MIN, "sites": out, "state": state, "groups": groups, "stateDr": state_dr, "groupsDr": groups_dr, "all": allpts}

def compat_light_dark(html):
    """Older phones (iOS Safari before 17.5, older Android browsers) ignore CSS light-dark(),
    which leaves colors such as the bar fills empty. Rewrite each light-dark(A,B) into a plain
    light value plus a prefers-color-scheme dark override, so every browser gets a color."""
    pat = re.compile(r"(--[\w-]+|[a-z-]+):light-dark\((#[0-9a-fA-F]{3,8}),(#[0-9a-fA-F]{3,8})\)")
    dark, n = {}, [0]
    def sub(m):
        prop, a, b = m.groups()
        if prop.startswith("--"):
            dark[prop] = b; return f"{prop}:{a}"
        n[0] += 1; v = f"--ld{n[0]}"; dark[v] = b
        return f"{prop}:var({v},{a})"
    html = pat.sub(sub, html)
    if not dark: return html
    light_extra = "".join(f"{k}:{pat_light}" for k, pat_light in [])
    decl = ";".join(f"{k}:{v}" for k, v in dark.items())
    block = f"\n@media (prefers-color-scheme:dark){{:root:not([data-theme=light]){{{decl}}}}}\n:root[data-theme=dark]{{{decl}}}\n"
    i = html.index("</style>")
    return html[:i] + block + html[i:]

BUREAU = {"FMBC": "Facilities Management (FMBC)", "OIT": "Information Technology", "7000": "Bureau code 7000",
          "Bureau not recorded": "Bureau not recorded (older records)"}
HIST_SITES = []  # sites that appear only in the assistance history (closed facilities and the like)

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("export", nargs="?")
    ap.add_argument("--date")
    ap.add_argument("--eap", help="EAP payment export (.xlsx); replaces the saved EAP totals")
    a = ap.parse_args()
    os.makedirs(SNAP, exist_ok=True)
    if a.export:
        d = a.date
        if not d:
            m = re.search(r"(20\d{2})(\d{2})(\d{2})", os.path.basename(a.export))
            if not m: sys.exit("Could not find a YYYYMMDD date in the file name; pass --date YYYY-MM-DD")
            d = f"{m[1]}-{m[2]}-{m[3]}"
        snap = read_export(a.export)
        with open(os.path.join(SNAP, f"{d}.json"), "w") as f:
            json.dump({k: list(v) for k, v in snap.items()}, f, indent=0)
        print(f"Saved snapshot {d}: {sum(v[0] for v in snap.values())} employees, {sum(v[1] for v in snap.values())} members")
    snaps = {}
    for p in sorted(glob.glob(os.path.join(SNAP, "*.json"))):
        snaps[os.path.basename(p)[:-5]] = {k: tuple(v) for k, v in json.load(open(p)).items()}
    if not snaps: sys.exit("No snapshots yet: pass an export file")
    data, warns = build(snaps, load_neon_members())
    HIST_SITES[:] = data.pop("history_sites")
    eap_path = os.path.join(DATA, "eap_totals.json")
    if a.eap:
        json.dump(read_eap(a.eap), open(eap_path, "w"), indent=0)
        print("Saved EAP totals from", a.eap)
    if os.path.exists(eap_path):
        data["eap"], unm = build_eap(combined_eap(eap_path), data["sites"])
        for u in unm: print("WARNING: EAP place not in locations.csv, counted with its region office:", u)
        # closed facilities with enough assists to show get a map point on the main page too (no membership)
        for h in HIST_SITES:
            e = data["eap"]["sites"].get(h["id"])
            if e and not e.get("small"):
                data["sites"].append({**h, "type": "Closed facility" if h.get("closed") else "Former site", "closed": True})
    # closed facilities are already in data["sites"] now, so swap in the history records instead of adding them twice
    eap_sites = [s for s in data["sites"] if not s.get("closed")] + HIST_SITES
    schema = lambda page: page_schema(page, data["dates"], data.get("eap"))
    nmp = os.path.join(DATA, "new_members.json")
    if os.path.exists(nmp):
        data["newMembers"] = build_new_members(nmp, data["sites"])
    for w in warns: print("WARNING:", w)
    geo = json.load(open(os.path.join(DATA, "florida_counties.json")))
    tpl = open(os.path.join(HERE, "template.html"), encoding="utf-8").read()
    blob = json.dumps({"data": data, "geo": geo}, separators=(",", ":")).replace("</", "<\\/")
    import base64
    logo = "data:image/webp;base64," + base64.b64encode(open(os.path.join(DATA, "logo.webp"), "rb").read()).decode()
    b64 = lambda n, t: f"data:{t};base64," + base64.b64encode(open(os.path.join(DATA, n), "rb").read()).decode()
    html = tpl.replace("__FAVICON__", b64("favicon.png", "image/png")).replace("__TOUCHICON__", b64("apple-touch-icon.png", "image/png")).replace("__LOGO__", logo).replace("__DASH_DATA__", blob)
    sp = os.path.join(DATA, "settings.json")
    settings = json.load(open(sp)) if os.path.exists(sp) else {}
    analytics = ""
    if settings.get("goatcounter_code"):
        analytics = f'<script data-goatcounter="https://{settings["goatcounter_code"]}.goatcounter.com/count" async src="https://gc.zgo.at/count.js"></script>'
    elif settings.get("cloudflare_beacon_token"):
        analytics = '<script defer src="https://static.cloudflareinsights.com/beacon.min.js" data-cf-beacon=\'{"token": "%s"}\'></script>' % settings["cloudflare_beacon_token"]
    pub = {"eapHelpUrl": settings.get("eap_help_url", ""), "eapHelpText": settings.get("eap_help_text", "")}
    fill = lambda t: t.replace("<!--ANALYTICS-->", analytics).replace("__SETTINGS__", json.dumps(pub).replace("</", "<\\/"))
    html = compat_light_dark(fill(html).replace("__SCHEMA__", schema("")))
    out = os.path.join(HERE, "dashboard.html")
    open(out, "w", encoding="utf-8").write(html)
    print("Wrote", out)
    at = os.path.join(HERE, "accessibility_template.html")
    if os.path.exists(at):
        page = open(at, encoding="utf-8").read().replace("__FAVICON__", b64("favicon.png", "image/png")).replace("__TOUCHICON__", b64("apple-touch-icon.png", "image/png")).replace("__LOGO__", logo)
        page = compat_light_dark(fill(page).replace("__SCHEMA__", schema("accessibility.html")))
        open(os.path.join(HERE, "accessibility.html"), "w", encoding="utf-8").write(page)
        print("Wrote", os.path.join(HERE, "accessibility.html"))
    mt = os.path.join(HERE, "membership_template.html")
    if os.path.exists(mt):  # membership over time page (counts only; small sites already merged)
        ds = data["dates"]
        mkind = lambda s: "cc" if s["type"] in ("Community Corrections", "CC regional office") else "co" if s["type"] == "Central Office" else "inst"
        mdata = {"dates": ds, "minShow": MIN_SHOW, **{k: data[k] for k in ("neonFrom", "employeesAsOf", "noLocation", "noDepartment")},
            "sites": [{"id": x["id"], "name": x["name"], "type": x["type"], "g": mkind(x), "region": x["region"], "circuit": x["circuit"],
                       "s": [x["series"].get(d) for d in ds]} for x in data["sites"] if not x["merged"] and x["series"]],
            "central": [{"name": c["name"], "v": c["series"][ds[-1]]} for c in data["central"] if c["series"].get(ds[-1])]}
        mblob = json.dumps(mdata, separators=(",", ":")).replace("</", "<\\/")
        mp = open(mt, encoding="utf-8").read().replace("__FAVICON__", b64("favicon.png", "image/png")).replace("__TOUCHICON__", b64("apple-touch-icon.png", "image/png")).replace("__LOGO__", logo).replace("__MEM_DATA__", mblob)
        open(os.path.join(HERE, "membership.html"), "w", encoding="utf-8").write(compat_light_dark(fill(mp).replace("__SCHEMA__", schema("membership.html"))))
        print("Wrote", os.path.join(HERE, "membership.html"))
    rt = os.path.join(HERE, "recent_template.html")
    if os.path.exists(eap_path) and os.path.exists(rt):  # assistance in the last 30 days
        recent = build_recent(eap_path, eap_sites, os.environ.get("CF_RECENT_END") or None)
        rblob = json.dumps({"recent": recent, "geo": geo}, separators=(",", ":")).replace("</", "<\\/")
        r = open(rt, encoding="utf-8").read().replace("__FAVICON__", b64("favicon.png", "image/png")).replace("__TOUCHICON__", b64("apple-touch-icon.png", "image/png")).replace("__LOGO__", logo).replace("__RECENT_DATA__", rblob)
        open(os.path.join(HERE, "recent.html"), "w", encoding="utf-8").write(compat_light_dark(fill(r).replace("__SCHEMA__", schema("recent.html"))))
        print("Wrote", os.path.join(HERE, "recent.html"))
    gt = os.path.join(HERE, "growth_template.html")
    if os.path.exists(eap_path) and os.path.exists(gt):
        growth = build_growth(combined_eap(eap_path), eap_sites)
        if growth:  # membership counts over time (counts only, sites under the privacy floor already merged)
            ds = data["dates"]
            kind = lambda s: "cc" if s["type"] in ("Community Corrections", "CC regional office") else "co" if s["type"] == "Central Office" else "inst"
            tot = lambda ss, d: [sum(x["series"].get(d, [0, 0])[0] for x in ss), sum(x["series"].get(d, [0, 0])[1] for x in ss)]
            growth["mem"] = {"dates": ds, "neonFrom": data["neonFrom"],
                "state": [[e, m + n] for (e, m), n in zip((tot(data["sites"], d) for d in ds), data["noLocation"])],
                "groups": {g: [tot([x for x in data["sites"] if kind(x) == g], d) for d in ds] for g in ("inst", "cc", "co")},
                "regions": {f"{g}|{r}": [tot([x for x in data["sites"] if kind(x) == g and x["region"] == r], d) for d in ds] for g in ("inst", "cc") for r in ("Region I", "Region II", "Region III", "Region IV")},
                "sites": {x["id"]: [x["series"].get(d) for d in ds] for x in data["sites"] if not x["merged"] and x["series"]}}
        gblob = json.dumps({"growth": growth, "geo": geo}, separators=(",", ":")).replace("</", "<\\/")
        g = open(gt, encoding="utf-8").read().replace("__FAVICON__", b64("favicon.png", "image/png")).replace("__TOUCHICON__", b64("apple-touch-icon.png", "image/png")).replace("__LOGO__", logo).replace("__GROWTH_DATA__", gblob)
        g = compat_light_dark(fill(g).replace("__SCHEMA__", schema("growth.html")))
        gout = os.path.join(HERE, "growth.html")
        open(gout, "w", encoding="utf-8").write(g)
        print("Wrote", gout)

if __name__ == "__main__":
    main()
