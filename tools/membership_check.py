#!/usr/bin/env python3
"""Feasibility check: can Neon CRM list active memberships of every type? Read-only.

This runs on GitHub Actions, whose logs are public: print statewide or region-level totals
only, never names, account numbers, or single records. The location-level comparison is
written to detail.json, which the workflow encrypts before printing."""
import json, os, sys, time
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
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
    out = ["Account ID", STATUS, TERM, LEVEL, EXP, START] + [int(ids[k]) for k in ("reg", "loc1", "loc2")]
    # pages are slow (several seconds each), so read a few at once; Neon caps pages at 200 rows
    t = time.time()
    first = search(neon, [(STATUS, "EQUAL", "Active")], out)
    pages = (first.get("pagination") or {}).get("totalPages", 0)
    print(f"first page {time.time()-t:.1f}s, {pages} pages")
    rows = list(first.get("searchResults") or [])
    with ThreadPoolExecutor(4) as pool:
        for n, r in enumerate(pool.map(lambda p: search(neon, [(STATUS, "EQUAL", "Active")], out, p), range(1, pages)), 2):
            rows += r.get("searchResults") or []
            if n % 20 == 0: print(f"  {n} pages, {time.time()-t:.0f}s")
    accts = defaultdict(list)
    for x in rows: accts[x["Account ID"]].append(x)
    print(f"Active rows {len(rows)}, distinct accounts {len(accts)}, most rows for one account {max(map(len, accts.values()))}")
    for f in (STATUS, TERM, LEVEL):
        print(f, Counter(str(x.get(f)) for x in rows).most_common(12))
    print("expires before today:", sum(1 for x in rows if x.get(EXP) and str(x[EXP])[:10] < today), "| no expiration:", sum(1 for x in rows if not x.get(EXP)))
    print("expiration month:", sorted(Counter(str(x.get(EXP))[:7] for x in rows).items())[:30])

    neon_n, by_term, detail_term = Counter(), defaultdict(Counter), defaultdict(Counter)
    for v in accts.values():
        x = v[-1]
        k = eap_place_key(clean(x.get("reg")), clean(x.get("loc1")), clean(x.get("loc2")))
        neon_n[k] += 1; detail_term[k][str(x.get(TERM))] += 1
        by_term[str(x.get(TERM))]["no region" if k == "UNKNOWN" else "no site" if k.endswith("|") or k.endswith("Unspecified") else "placed"] += 1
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
