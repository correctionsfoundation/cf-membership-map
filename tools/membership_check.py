#!/usr/bin/env python3
"""Feasibility check: can Neon CRM list active memberships of every type? Read-only.

This runs on GitHub Actions, whose logs are public: print field names and statewide or
region-level totals only, never names, account numbers, or single records."""
import os, sys
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "build"))
from neon_sync import Neon  # noqa: E402


def soft(neon, method, path, body=None):
    try: return neon.call(method, path, body)
    except SystemExit as e: print("  ", e)


def main():
    neon = Neon(os.environ["NEON_ORG_ID"].strip(), os.environ["NEON_API_KEY"].strip())
    for kind in ("searchFields", "outputFields"):
        r = soft(neon, "GET", f"/accounts/search/{kind}") or {}
        std = r.get("standardFields") or []
        print(kind, len(std), "standard;", len(r.get("customFields") or []), "custom")
        for f in std:
            name = f.get("fieldName") if isinstance(f, dict) else f
            if any(w in str(name).lower() for w in ("member", "deceased", "account id", "account type")):
                print("  ", name, (f.get("operators") or "") if isinstance(f, dict) else "")
    for p in ("levels", "terms"):
        for x in soft(neon, "GET", f"/memberships/{p}") or []:
            print(p, {k: x.get(k) for k in ("name", "status", "termUnit", "termDuration", "autoRenewal") if k in x})


if __name__ == "__main__":
    main()
