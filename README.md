# Corrections Foundation Membership and Employee Assistance Map

Public dashboard of Corrections Foundation membership across Florida Department of Corrections institutions, Community Corrections circuits and Central Office.

Live at https://map.correctionsfoundation.org

`index.html` is generated; it is rebuilt from each monthly membership export (employee and member counts only) and pushed here. Do not edit it by hand.

## Neon CRM sync

`.github/workflows/neon-sync.yml` pulls employee assistance payments from the Neon CRM custom object `Employee_Assistance_c` five times a day, places each payment by the linked employee's `reg`, `loc1`, and `loc2` account fields, rebuilds the pages from `build/`, and commits them when the totals change. It needs three repository secrets: `NEON_ORG_ID`, `NEON_API_KEY`, and `DATA_KEY` (unlocks `build/private.enc`, the saved membership snapshots and 1999–2025 assistance history). Only location totals are published; the job never saves or prints names or single payments.
