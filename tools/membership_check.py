#!/usr/bin/env python3
"""Feasibility check: can Neon CRM list active memberships of every type? Read-only.

This runs on GitHub Actions, whose logs are public: print statewide or region-level totals
only, never names, account numbers, or single records. The location-level comparison is
written to detail.json, which the workflow encrypts before printing."""
import json, os, sys, time
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "build"))
from neon_sync import Neon, clean  # noqa: E402
from build_dashboard import eap_place_key  # noqa: E402

STATUS, EXP, START = "Account Current Membership Status", "Membership Expiration Date", "Membership Start Date"
TERM, LEVEL, ENR = "Membership Term", "Membership Level", "Membership Enrollment Date"


def search(neon, fields, out, page=0, size=200):
    return neon.call("POST", "/accounts/search", {
        "searchFields": [{"field": f, "operator": o, **({} if v is None else {"value": v})} for f, o, v in fields],
        "outputFields": out, "pagination": {"currentPage": page, "pageSize": size}})


def total(neon, label, fields):
    try: print(f"  {label}: {(search(neon, fields, ['Account ID'], size=1).get('pagination') or {}).get('totalResults')}")
    except SystemExit as e: print(f"  {label}: {e}")


def main():
    neon = Neon(os.environ["NEON_ORG_ID"].strip(), os.environ["NEON_API_KEY"].strip())
    today = datetime.now(ZoneInfo("America/New_York")).date().isoformat()
    print("Totals by filter")
    for v in ("Active", "Inactive"):
        total(neon, f"status = {v}", [(STATUS, "EQUAL", v)])
    total(neon, "status blank", [(STATUS, "BLANK", None)])
    total(neon, "membership expires today or later", [(EXP, "GREATER_AND_EQUAL", today)])
    total(neon, "active, deceased", [(STATUS, "EQUAL", "Active"), ("Deceased", "EQUAL", "Yes")])
    total(neon, "active, company account", [(STATUS, "EQUAL", "Active"), ("Account Type", "EQUAL", "Company")])

    fields = neon.call("GET", "/customFields?category=Account")
    fields = fields if isinstance(fields, list) else fields.get("customFields") or []
    ids = {str(f.get("name")).lower(): f.get("id") for f in fields}
    active, loc = [(STATUS, "EQUAL", "Active")], [int(ids[k]) for k in ("reg", "loc1", "loc2")]
    out = ["Account ID"] + loc
    for label, cols in (("location only", out), ("with membership fields", out + [STATUS, TERM, LEVEL, EXP, START])):
        t = time.time(); r = search(neon, active, cols); print(f"first page, {label}: {time.time()-t:.1f}s")
    sample = r.get("searchResults") or []
    for f in (TERM, LEVEL): print(f"  {f} on the first page:", Counter(str(x.get(f)) for x in sample).most_common(12))
    print("  expiration month on the first page:", sorted(Counter(str(x.get(EXP))[:7] for x in sample).items()))
    far = (datetime.now(ZoneInfo("America/New_York")).date() + timedelta(days=45)).isoformat()

    def read(fields, cols, label):
        t = time.time(); first = search(neon, fields, cols)
        pages, rows = (first.get("pagination") or {}).get("totalPages", 0), list(first.get("searchResults") or [])
        with ThreadPoolExecutor(5) as pool:
            for n, r in enumerate(pool.map(lambda p: search(neon, fields, cols, p), range(1, pages)), 2):
                rows += r.get("searchResults") or []
                if n % 10 == 0: print(f"  {label}: {n} of {pages} pages, {time.time()-t:.0f}s")
        print(f"{label}: {len(rows)} rows in {time.time()-t:.0f}s"); return rows
    longer = read(active + [(EXP, "GREATER_AND_EQUAL", far)], out + [TERM, LEVEL, EXP], "active, expires 45+ days out (annual)")
    for f in (TERM, LEVEL): print(f"  {f}:", Counter(str(x.get(f)) for x in longer).most_common(12))
    annual = {x["Account ID"] for x in longer}
    rows = read(active, out, "all active")
    accts = defaultdict(list)
    for x in rows: accts[x["Account ID"]].append(x)
    print(f"Active rows {len(rows)}, distinct accounts {len(accts)}, most rows for one account {max(map(len, accts.values()))}")
    neon_n, by_term, detail_term = Counter(), defaultdict(Counter), defaultdict(Counter)
    for v in accts.values():
        x = v[-1]
        k = eap_place_key(clean(x.get("reg")), clean(x.get("loc1")), clean(x.get("loc2")))
        neon_n[k] += 1; detail_term[k][("annual" if x["Account ID"] in annual else "payroll or short term")] += 1
        by_term[("annual" if x["Account ID"] in annual else "payroll or short term")]["no region" if k == "UNKNOWN" else "no site" if k.endswith("|") or k.endswith("Unspecified") else "placed"] += 1
    print("placement by term:", {k: dict(v) for k, v in by_term.items()})
    snaps = os.path.join("build", "data", "snapshots")
    last = sorted(os.listdir(snaps))[-1]
    state = {k: v for k, v in json.load(open(os.path.join(snaps, last))).items() if isinstance(v, list)}
    g = lambda c: Counter({}) if not c else sum((Counter({k.split("|")[0]: n}) for k, n in c.items()), Counter())
    a, b = g(neon_n), g({k: v[1] for k, v in state.items()})
    print(f"Neon active vs state export {last[:10]}")
    for k in sorted(set(a) | set(b)): print(f"  {k}: Neon {a[k]}, state {b[k]}, difference {a[k]-b[k]:+d}")
    print(f"  Total: Neon {sum(a.values())}, state {sum(b.values())}")
    json.dump({"neon": neon_n, "terms": detail_term, "state": state}, open("/tmp/detail.json", "w"))


if __name__ == "__main__":
    main()
