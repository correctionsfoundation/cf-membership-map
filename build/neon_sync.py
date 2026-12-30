#!/usr/bin/env python3
"""Pull employee assistance payments from Neon CRM and save location totals for the dashboard.

  NEON_ORG_ID=... NEON_API_KEY=... python3 neon_sync.py            save data/eap_totals.json
  NEON_ORG_ID=... NEON_API_KEY=... python3 neon_sync.py --check    print summary totals only

For every record in the Employee_Assistance_c custom object it reads the amount
(Amount_c), payment date (Payment_Date_c), type (Type_c, Employee Assistance or
Disaster Relief), and the linked employee account (Employee_c). It then reads
that account's custom fields reg, loc1, loc2, and loc3 to place the payment.

Once a week, on Wednesday, it also counts every active member by location
(data/neon_members/DATE.json).

Privacy: only day-by-location totals are written. No names, account numbers,
or single payments are saved or printed. This runs on GitHub Actions, whose logs
are public, so everything printed is a statewide or region-level total.
"""
import argparse, base64, json, os, re, sys, time, urllib.error, urllib.request
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime, timedelta

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from build_dashboard import aggregate_eap, eap_place_key, load_locations, slug  # noqa: E402

API = "https://api.neoncrm.com/v2"
OBJECT = "Employee_Assistance_c"
F_AMOUNT, F_DATE, F_TYPE, F_EMP = "Amount_c", "Payment_Date_c", "Type_c", "Employee_c"
ACCOUNT_FIELDS = ("reg", "loc1", "loc2", "loc3")
# The QuickBooks history (data/eap_history.json) covers payments through Sept 30, 2025 and was
# de-duplicated against the Neon export that starts Sept 2, 2025. Neon records before that day
# are already in the history, so they are skipped to avoid counting them twice.
START = "2025-09-02"
PAUSE = 0.25  # stay under Neon's rate limit (about 5 calls a second)


class Neon:
    def __init__(self, org, key):
        self.auth = "Basic " + base64.b64encode(f"{org}:{key}".encode()).decode()
        self.calls = 0

    def call(self, method, path, body=None):
        data = json.dumps(body).encode() if body is not None else None
        for attempt in range(6):
            req = urllib.request.Request(API + path, data=data, method=method, headers={
                "Authorization": self.auth, "Content-Type": "application/json",
                "Accept": "application/json", "NEON-API-VERSION": "2.10"})
            time.sleep(PAUSE)
            self.calls += 1
            try:
                with urllib.request.urlopen(req, timeout=60) as r:
                    return json.load(r)
            except urllib.error.HTTPError as e:
                if e.code in (429, 500, 502, 503, 504) and attempt < 5:
                    time.sleep(2 ** attempt * 2); continue
                # never print the response body: it can hold record details
                sys.exit(f"Neon API error {e.code} on {method} {path.split('?')[0]}")
            except urllib.error.URLError as e:
                if attempt < 5: time.sleep(2 ** attempt * 2); continue
                sys.exit(f"Could not reach Neon CRM: {e.reason}")


def records(neon):
    page, out = 0, []
    while True:
        r = neon.call("POST", f"/customObjects/{OBJECT}/records/list", {
            "searchCriteriaList": [],
            "outputColumnList": [F_AMOUNT, F_DATE, F_TYPE, F_EMP + ".id"],
            "pageParam": {"currentPage": page, "pageSize": 200}})
        for rec in r.get("results") or []:
            out.append({p.get("name"): p.get("value") for p in rec.get("recordData") or []})
        pg = r.get("pagination") or {}
        page += 1
        if page >= (pg.get("totalPages") or 0): break
    return out


def account_location(neon, acct_id):
    r = neon.call("GET", f"/accounts/{acct_id}")
    body = r.get("individualAccount") or r.get("companyAccount") or {}
    vals = {}
    for f in body.get("accountCustomFields") or []:
        name = str(f.get("name") or "").strip().lower()
        if name in ACCOUNT_FIELDS:
            v = f.get("value")
            if v in (None, "") and f.get("optionValues"):
                v = ", ".join(str(o.get("name") or "") for o in f["optionValues"])
            vals[name] = v
    return vals


def parse_day(v):
    s = str(v or "").strip()
    for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%Y-%m-%dT%H:%M:%S", "%m/%d/%y"):
        try: return datetime.strptime(s[:19] if "T" in s else s[:10], fmt).date().isoformat()
        except ValueError: pass
    return None


def parse_amount(v):
    try: return float(re.sub(r"[^0-9.\-]", "", str(v or "")) or 0)
    except ValueError: return 0.0


def account_id(v):
    """Employee_c is a lookup to an account; Neon may return the id itself or an object holding it."""
    if isinstance(v, dict): v = v.get("id") or v.get("accountId") or v.get("value")
    s = str(v or "").strip()
    if re.fullmatch(r"\d+", s): return s
    m = re.search(r"\((\d+)\)\s*$", s) or re.search(r"(?:^|\D)(\d{3,})\s*$", s)  # "Name (12345)"
    return m[1] if m else None


def shape(v):
    """A value's shape with every letter and digit masked, safe to print in public logs."""
    if isinstance(v, dict): return "object with keys " + ", ".join(sorted(v))
    if isinstance(v, list): return f"list of {len(v)}"
    return re.sub(r"[0-9]", "9", re.sub(r"[A-Za-z]+", "a", str(v)))[:30] if v not in (None, "") else "(empty)"


def clean(v):
    s = "" if v is None else str(v).strip()
    return "" if s in ("0", "#VALUE!", "None") else s


def probe(neon):
    """Show how Neon lays out the object: field names and types, and masked value shapes only."""
    def soft(method, path, body=None):
        try: return neon.call(method, path, body)
        except SystemExit as e: print("  ", e); return None
    meta = soft("GET", f"/customObjects/{OBJECT}") or {}
    for f in meta.get("fields") or meta.get("customObjectFields") or []:
        print("  field:", {k: f.get(k) for k in ("name", "apiAlias", "displayName", "dataType", "fieldType", "lookupObject", "referenceObject") if k in f})
    print("  object keys:", sorted(meta))
    flds = soft("GET", f"/customObjects/{OBJECT}/fields?currentPage=0&pageSize=50") or {}
    for f in (flds.get("results") if isinstance(flds, dict) else flds) or []:
        print("  field:", {k: (v if not isinstance(v, (dict, list)) else (sorted(v) if isinstance(v, dict) else "list")) for k, v in f.items() if k not in ("description", "helpText")})
    for cols in (["id"], ["Id"], [F_EMP + ".id"], [F_EMP + ".accountId"], [F_EMP + ".Account ID"], [F_EMP + "_id"], ["recordId"]):
        r = soft("POST", f"/customObjects/{OBJECT}/records/list", {"searchCriteriaList": [], "outputColumnList": cols + [F_EMP], "pageParam": {"currentPage": 0, "pageSize": 3}})
        if r:
            rec = (r.get("results") or [{}])[0]
            print(f"  columns {cols}: record keys {sorted(rec)}; data", [(p.get("name"), shape(p.get("value"))) for p in rec.get("recordData") or []])


NEW_DAYS = 30  # rolling 30 days (user, Dec 22); renewals never count, only first-ever enrollments


def new_members(neon):
    """Members whose first-ever Neon membership began in the last 30 days, counted by location.
    Neon's records start in Oct 2025 (the import), so a first enrollment after that is a genuine new member."""
    today = eastern_today()
    start = today - timedelta(days=NEW_DAYS - 1)
    acf = neon.call("GET", "/customFields?category=Account")
    acf = acf if isinstance(acf, list) else acf.get("customFields") or []
    ids = {str(f.get("name")).lower(): f.get("id") for f in acf}
    cols = [int(ids[k]) for k in ("reg", "loc1", "loc2")]
    F = "First Membership Enrollment Date"
    rows, page = [], 0
    while True:
        r = neon.call("POST", "/accounts/search", {
            "searchFields": [{"field": F, "operator": "GREATER_AND_EQUAL", "value": start.isoformat()}],
            "outputFields": ["Account ID", F] + cols, "pagination": {"currentPage": page, "pageSize": 200}})
        rows += r.get("searchResults") or []
        page += 1
        if page >= (r.get("pagination") or {}).get("totalPages", 0): break
    places = Counter()
    for x in rows:
        if str(x.get(F) or "")[:10] > today.isoformat(): continue
        places[eap_place_key(clean(x.get("reg")), clean(x.get("loc1")), clean(x.get("loc2")))] += 1
    print(f"New members {start} to {today}: {sum(places.values())}")
    for g, n in sorted(Counter(k.split("|")[0] for k in places.elements()).items()):
        print(f"  {g}: {n}")
    return {"from": start.isoformat(), "to": today.isoformat(), "places": dict(places)}


def eastern_today():
    try:
        from zoneinfo import ZoneInfo
        return datetime.now(ZoneInfo("America/New_York")).date()
    except Exception:
        return datetime.utcnow().date()


# ---------- active members, once a week ----------
MEMBER_DAY = 2          # Wednesday (user, Dec 22, 2026)
MAX_DROP = 0.05         # hold the count if it falls more than this since the last one (see member_problem)
STATUS = "Account Current Membership Status"
# Neon's Central Office division names -> the department names in the state export. Code 7000 is the
# Secretary's budget entity; loc3 names the office inside it (see secretary_office).
SECRETARY = "SECRETARY'S OFFICE, INSPECTOR GENERAL, AND GENERAL COUNSEL"
MAX_UNNAMED = 0.05      # show the 7000 offices as one line when loc3 is missing for more than this share
DIVISIONS = {"OFFICE OF THE SECRETARY": "SECRETARY'S OFFICE", "SECRETARY'S OFFICE": "SECRETARY'S OFFICE",
             "CHIEF OF STAFF": "CHIEF OF STAFF OFFICE", "INSPECTOR GENERAL": "INSPECTOR GENERAL", "GENERAL COUNSEL": "GENERAL COUNSEL",
             "FMBC": "FACILITIES SERVICES", "OIT": "OFFICE OF INFORMATION TECHNOLOGY", "INFORMATION TECHNOLOGY": "OFFICE OF INFORMATION TECHNOLOGY", "COMMUNICATION": "PUBLIC AFFAIRS",
             "PROGRAMS AND REENTRY": "PROGRAM SERVICES", "PROGRAMS AND RE-ENTRY": "PROGRAM SERVICES",
             "SECURITY AND INSTITUTIONAL OPERATIONS": "SECURITY & INST MGMT."}
SAME_NAME = {"ADMINISTRATION", "COMMUNITY CORRECTIONS", "FINANCIAL MANAGEMENT", "HEALTH SERVICES", "HUMAN RESOURCES",
             "LEGISLATIVE AFFAIRS", "STRATEGIC INITIATIVES"}


def secretary_office(l3):
    """The office inside code 7000 that loc3 names, or None. Neon also spells it "INPSECTOR GENERAL". Legal
    Services and Policy Management & Inmate Appeals together match the export's General Counsel count."""
    t = l3.upper()
    if re.match(r"IN[SP]{2}ECTOR GENERAL", t): return "INSPECTOR GENERAL"
    if re.match(r"GENERAL COUNSEL|LEGAL SERVICES|POLICY MANAGEMENT", t): return "GENERAL COUNSEL"
    if re.fullmatch(r"70000\d{3}", t) or t.startswith(("SECRETARY", "OFFICE OF THE SECRETARY")): return "SECRETARY'S OFFICE"
    if t.startswith("CHIEF OF STAFF"): return "CHIEF OF STAFF OFFICE"
    return None


def short_name(loc):
    """'MOORE HAVEN CF' and 'MOOREHAVEN' are the same place: drop CI/CF and spaces."""
    return re.sub(r"[^A-Z0-9]", "", re.sub(r"\b(CI|CF)$", "", loc.upper().strip()))


def member_places():
    """A function that turns reg, loc1, loc2, and loc3 into ("site", id), ("central", department),
    ("central", "") for Central Office without a department, or ("none", "") for no usable location."""
    circuits, offices, cc_offices, inst, anywhere = {}, {}, {}, {}, {}
    for l in load_locations():
        sec, loc = l["export_key"].split("|", 1)
        sid = slug(l["name"])
        if l["type"] == "Community Corrections": circuits[int(l["circuit"])] = sid
        elif l["type"] == "CC regional office": cc_offices[sec] = sid
        elif l["type"] == "Regional office": offices[sec] = sid
        elif l["type"] == "Institution":
            inst[(sec, short_name(loc))] = sid; anywhere[short_name(loc)] = sid

    def institution(sec, names):
        for n in filter(None, map(short_name, names)):
            sid = inst.get((sec, n)) or anywhere.get(n)
            if sid: return sid

    def circuit(names):
        for n in names:
            m = re.search(r"\bCIR(?:C|CUIT)?\b\.?\s*0*(\d+)", n.upper())
            if m and int(m[1]) in circuits: return circuits[int(m[1])]

    # imports don't always put the location in the same field, so look at the usual field first, then the others
    def place(reg, l1, l2, l3=""):
        key = eap_place_key(reg, l1, l2)
        if key == "UNKNOWN":
            sid = institution("", (l1, l2)) or circuit((l1, l2))
            return ("site", sid) if sid else ("none", "")
        sec, loc = key.split("|", 1)
        if sec == "CENTRAL OFFICE":
            if l2 == "7000": return "central", secretary_office(l3) or "7000"
            for d in (l2.upper(), l1.upper(), l3.upper()):  # loc1 names the department for some contractors
                if d in DIVISIONS or d in SAME_NAME: return "central", DIVISIONS.get(d, d)
            return "central", (secretary_office(l3) or "") if not l2 else ""
        if sec.endswith(" CC"):
            sid = circuit((l2, l1, l3))
            if sid: return "site", sid
            return ("site", cc_offices[sec]) if l2 and sec in cc_offices else ("none", "")
        sid = institution(sec, (l1,))
        if sid: return "site", sid
        if loc == "OFFICE" or loc.upper() == f"{sec} OFFICE":
            return ("site", offices[sec]) if sec in offices else ("none", "")
        sid = institution(sec, (l2, l3))
        return ("site", sid) if sid else ("none", "")
    return place


NEW_NAME = 5  # flag a location name the dashboard doesn't know when at least this many members have it
NOT_PLACES = {"", "UNKNOWN", "CENTRAL OFFICE", "COMMUNITY CORRECTIONS", "LIFETIME MEMBER", "BOARD MEMBER", "7000"}  # "Unknown" = statewide only (user, Dec 29)


def new_names(seen):
    """Location names from the last import that need to be matched to the map, with how many members have each."""
    names = Counter()
    for vals, n in seen.items():
        reg, l1, l2, l3 = vals.split("|", 3)
        name = next((x for x in ((l3, l2, l1) if l2 == "7000" else (l2, l1, l3)) if x.upper() not in NOT_PLACES), None)
        if name: names[f"{name} ({reg or 'no region'})"] += n
    return [(k, n) for k, n in names.most_common() if n >= NEW_NAME]


def settle_secretary(central):
    """Keep the offices under code 7000 separate when loc3 names nearly all of them; otherwise combine them."""
    offices = ("SECRETARY'S OFFICE", "CHIEF OF STAFF OFFICE", "INSPECTOR GENERAL", "GENERAL COUNSEL")
    central = Counter(central)
    unnamed = central.pop("7000", 0)
    if unnamed > MAX_UNNAMED * (unnamed + sum(central[o] for o in offices)):
        central[SECRETARY] = unnamed + sum(central.pop(o, 0) for o in offices)
    elif unnamed:
        central[""] += unnamed
    return central


def members(neon):
    """Every active membership (payroll, annual, and lifetime), counted by location."""
    fields = neon.call("GET", "/customFields?category=Account")
    fields = fields if isinstance(fields, list) else fields.get("customFields") or []
    ids = {str(f.get("name")).lower(): f.get("id") for f in fields}
    cols = ["Account ID"] + [int(ids[k]) for k in ACCOUNT_FIELDS]

    def page(n):
        return neon.call("POST", "/accounts/search", {
            "searchFields": [{"field": STATUS, "operator": "EQUAL", "value": "Active"}],
            "outputFields": cols, "pagination": {"currentPage": n, "pageSize": 200}})
    first = page(0)
    info = first.get("pagination") or {}
    rows = list(first.get("searchResults") or [])
    with ThreadPoolExecutor(5) as pool:  # each page takes several seconds
        for r in pool.map(page, range(1, info.get("totalPages") or 1)): rows += r.get("searchResults") or []
    people = {x["Account ID"]: x for x in rows}
    want = info.get("totalResults") or 0
    if not people or len(people) < want * 0.995:
        sys.exit(f"Neon returned {len(people)} of {want} active members")
    place, out, seen = member_places(), {"sites": Counter(), "central": Counter(), "noLocation": 0}, Counter()
    for x in people.values():
        vals = tuple(clean(x.get(k)) for k in ACCOUNT_FIELDS)
        kind, name = place(*vals)
        if kind == "site": out["sites"][name] += 1
        elif kind == "central": out["central"][name] += 1
        else: out["noLocation"] += 1
        if kind == "none" or name in ("", "7000"): seen["|".join(vals)] += 1
    out["central"] = settle_secretary(out["central"])
    out = {"sites": dict(sorted(out["sites"].items())), "central": dict(sorted(out["central"].items())), "noLocation": out["noLocation"]}
    print(f"Active members: {member_total(out)}, {out['noLocation']} without a location")
    return out, seen


def member_total(m):
    return sum(m["sites"].values()) + sum(m["central"].values()) + m["noLocation"]


def member_files(folder):
    return sorted(f for f in (os.listdir(folder) if os.path.isdir(folder) else []) if re.fullmatch(r"\d{4}-\d\d-\d\d\.json", f))


def members_due(folder, today):
    """True when nothing has been counted since the most recent Wednesday, so a missed run catches up."""
    files = member_files(folder)
    wednesday = today - timedelta(days=(today.weekday() - MEMBER_DAY) % 7)
    return not files or files[-1][:10] < wednesday.isoformat()


def member_problem(new, folder):
    """Payroll memberships last 14 days, so a late renewal batch in Neon would make most members look
    inactive. Hold the count when it falls too far."""
    files = member_files(folder)
    if not files: return None
    old = member_total(json.load(open(os.path.join(folder, files[-1]))))
    if member_total(new) < old * (1 - MAX_DROP):
        return f"active members fell from {old} to {member_total(new)}"


def update_members(neon, folder):
    today = eastern_today()
    if not members_due(folder, today): print("Members: already counted this week."); return
    try:
        new, seen = members(neon)
        problem = member_problem(new, folder)
    except SystemExit as e:
        problem = str(e)
    if problem:  # keep last week's count and try again on the next run
        print(f"::warning::Member counts were not updated: {problem}."); return
    # the workflow fails its last step when this file exists, after publishing, so GitHub sends an email
    names = new_names(seen)
    if names:
        with open(os.path.join(os.path.dirname(folder), "member_alert.txt"), "w") as f:
            f.write("The member counts are published, but these location names are new to the map: "
                    + "; ".join(f"{k}, {n} members" for k, n in names) + "\n")
    os.makedirs(folder, exist_ok=True)
    for f in member_files(folder):  # a count less than 6 days old is replaced, so the history stays weekly
        if (today - date.fromisoformat(f[:10])).days < 6: os.remove(os.path.join(folder, f))
    json.dump(new, open(os.path.join(folder, f"{today}.json"), "w"), indent=0)
    print("Saved member counts for", today)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--members-check", metavar="FILE", help="count active members only, and write the counts to FILE")
    ap.add_argument("--check", action="store_true", help="print summary totals, save nothing")
    ap.add_argument("--probe", action="store_true", help="print the object's field layout (no values) and stop")
    ap.add_argument("--out", default=os.path.join(HERE, "data", "eap_totals.json"))
    a = ap.parse_args()
    org, key = os.environ.get("NEON_ORG_ID", "").strip(), os.environ.get("NEON_API_KEY", "").strip()
    if not org or not key: sys.exit("NEON_ORG_ID and NEON_API_KEY must be set")
    neon = Neon(org, key)
    if a.probe: return probe(neon)
    if a.members_check:
        m, seen = members(neon)
        json.dump({"members": m, "unplaced": seen, "newNames": new_names(seen)}, open(a.members_check, "w")); return

    rows = records(neon)
    print(f"Neon records in {OBJECT}: {len(rows)}")
    if not rows: sys.exit("No records came back from Neon; leaving the site as it is.")
    missing = [f for f in (F_AMOUNT, F_DATE, F_TYPE, F_EMP) if not any(f in r or f + ".id" in r for r in rows)]
    if missing: sys.exit(f"Neon did not return these fields: {', '.join(missing)}")

    # Employee_c holds the employee's name; Neon adds the linked account number as Employee_c.id
    for r in rows: r[F_EMP] = r.get(F_EMP + ".id") or r.get(F_EMP)
    # only look up employees with payments the dashboard counts (older ones are in the QuickBooks history)
    rows = [dict(r, _day=parse_day(r.get(F_DATE))) for r in rows]
    ids = sorted({i for i in (account_id(r.get(F_EMP)) for r in rows if (r["_day"] or "") >= START) if i})
    print(f"Linked employee accounts: {len(ids)}")
    odd = Counter(shape(r.get(F_EMP)) for r in rows if (r["_day"] or "") >= START and not account_id(r.get(F_EMP)))
    for k, c in odd.most_common(5): print(f"  {c} records have {F_EMP} shaped like: {k}")
    locs, seen_fields = {}, Counter()
    for n, i in enumerate(ids, 1):
        locs[i] = account_location(neon, i)
        seen_fields.update(locs[i].keys())
        if n % 250 == 0: print(f"  read {n} of {len(ids)} accounts")
    for f in ACCOUNT_FIELDS:
        print(f"  accounts with {f} filled in: {sum(1 for v in locs.values() if clean(v.get(f)))} of {len(ids)}")
    if ids and not seen_fields:
        sys.exit("None of the accounts has custom fields named reg, loc1, loc2, or loc3; check the field names.")

    recs, skipped, problems = [], Counter(), Counter()
    for r in rows:
        day = r["_day"]
        if not day: skipped["no payment date yet (not counted)"] += 1; continue
        if day < START: skipped["before Sept 2, 2025 (already in the QuickBooks history)"] += 1; continue
        typ = "dr" if str(r.get(F_TYPE) or "").strip().lower().startswith("disaster") else "ea"
        if not str(r.get(F_TYPE) or "").strip(): problems["no type (counted as employee assistance)"] += 1
        acct = account_id(r.get(F_EMP))
        if not acct: problems["no linked employee"] += 1
        v = locs.get(acct, {})
        reg, l1, l2 = clean(v.get("reg")), clean(v.get("loc1")), clean(v.get("loc2"))
        recs.append((day, eap_place_key(reg, l1, l2), typ, parse_amount(r.get(F_AMOUNT))))
    for k, c in (skipped + problems).items(): print(f"  {c} records: {k}")

    eap = aggregate_eap(recs)
    eap["source"] = "Neon CRM"
    eap["synced"] = datetime.utcnow().strftime("%Y-%m-%dT%H:%MZ")

    # summary safe for public logs: statewide and region-level totals only
    tot = lambda keys: [sum(eap["places"][k][t][0] for k in keys for t in ("ea", "dr")),
                        sum(eap["places"][k][t][1] for k in keys for t in ("ea", "dr"))]
    groups = Counter()
    for k in eap["places"]:
        groups[k.split("|")[0]] += 0
    print(f"Payments {eap['from']} to {eap['to']}: {tot(eap['places'])[0]} assists, ${tot(eap['places'])[1]:,.2f}")
    for t, label in (("ea", "Employee Assistance"), ("dr", "Disaster Relief")):
        print(f"  {label}: {sum(v[t][0] for v in eap['places'].values())} assists, ${sum(v[t][1] for v in eap['places'].values()):,.2f}")
    for g in sorted(groups):
        n, d = tot([k for k in eap["places"] if k.split("|")[0] == g])
        print(f"  {g}: {n} assists, ${d:,.2f}")
    print(f"Neon API calls: {neon.calls}")
    nm = new_members(neon)
    if a.check:
        print("Check only; nothing saved."); return
    json.dump(eap, open(a.out, "w"), indent=0)
    json.dump(nm, open(os.path.join(os.path.dirname(a.out), "new_members.json"), "w"), indent=0)
    print("Saved", a.out, "and new_members.json")
    update_members(neon, os.path.join(os.path.dirname(a.out), "neon_members"))


if __name__ == "__main__":
    main()
