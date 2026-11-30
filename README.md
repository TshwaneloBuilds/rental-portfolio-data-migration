# Rental Portfolio Data Migration: a worked example in Excel

A one-day practice project that models what a Data Migration Specialist does when a new client's data is taken on to a rental portfolio management platform: profile a messy legacy export, cleanse and validate it, load what is valid, hand the rest back to the client with reasons, and prove the numbers reconcile.

All data is synthetic. No real people, companies or ID numbers are used.

![Progress update](docs/progress-update.png)

## The scenario

A fictional client, **Harbourview Property Group**, is moving about 170 units across 12 Cape Town properties off a legacy system. The system exports five CSV files: properties, units, tenants, leases and opening balances (as at 31 October 2026). The export is deliberately messy, the way real take-on data is: mixed date formats, rents stored as text (`R 12 850.00`), duplicate tenants, leases pointing at units that do not exist, overlapping leases, invalid ID numbers, and credits written in brackets.

## Result

| Entity | Source rows | Duplicates removed | Held for client | Ready to load |
|---|---|---|---|---|
| Leases | 157 | 0 | 13 | **144** |
| Opening balances | 161 | 2 | 18 | **141** |

Rent roll (R2,257,465), deposits (R2,782,550) and opening balances (net R1,015,745) all reconcile to source with a difference of zero. Properties, Units and Tenants are profiled and logged; they are not loaded in this exercise.

## What is in the repo

```
Harbourview_Migration_Workbook.xlsx   the full project (start on the About and Progress Update sheets)
data/source/                          the five legacy CSV exports (input)
data/output/                          load_leases.csv, load_opening_balances.csv, exceptions.csv
docs/                                 screenshots
```

Sheets in the workbook: `About`, `Progress Update`, `Issues Log` (38 issues), `Reconciliation`, `Exceptions`, `Load_Leases`, `Load_Balances`, the `Work_` sheets (cleansing and validation columns) and the untouched `Raw_` sheets.

## Method

1. **Profile** every raw column: blanks, distinct values, formats, duplicate keys. Findings go to the Issues Log with rows affected and severity.
2. **Cleanse** in helper columns beside the original data, so the raw value is always visible. Examples: dates in three layouts converted to real dates; text amounts such as `R 15 350.00` and `(7,675.00)` converted to signed numbers; escalation written as `8%`, `8` and `0.08` normalised to one value.
3. **Validate** against the other sheets and the business rules. Each lease gets a `Status` (OK, Warn, Reject) and a plain-language `Reason`.
4. **Load** valid records, and list everything else on the Exceptions sheet with the action the client needs to take.
5. **Reconcile** counts (source = duplicates removed + held + loaded) and Rand values (source = held + loaded), plus integrity checks.
6. **Report** progress: headline numbers, what blocks sign-off, and a written update for the team.

Formulas worth a look:

```
Overlap test (counts earlier leases on the same unit still running when this one starts):
=COUNTIFS($I$2:$I$158,I2,$J$2:$J$158,"<"&J2,$K$2:$K$158,">="&J2)

Locale-safe text to number (handles "R 15 350.00", "R15,350.00", "8%"):
=NUMBERVALUE(SUBSTITUTE(F2,"R",""),".",",")

Lookup that does not break on untidy keys:
=INDEX(Work_Properties!$H$2:$H$13,MATCH(UPPER(TRIM(B2)),Work_Properties!$J$2:$J$13,0))
```

## Decisions and assumptions

- **Reject** (do not load) when a record cannot be trusted: unit or tenant does not exist, end date before start date, zero or negative rent, overlapping lease, missing balance. **Warn** (load and flag) when the client should confirm something: missing deposit, active lease on a unit marked Vacant.
- Slash dates are read day-first (dd/mm/yyyy), the South African convention. This would be confirmed with the client.
- Where two leases overlap on one unit, the earlier is kept and the later is held.
- A lease that expired before the cut-over date on an occupied unit is loaded as a holdover (48 leases).
- A duplicate tenant is merged only when the ID, email or phone also matches, never on name alone. 16 tenant rows share a name; 6 pairs are confirmed duplicates and 2 pairs are held for the client because nothing else matches.
- Balances follow their lease: a balance for a held or missing lease is not loaded.

## Limitations and next steps

- Properties, Units and Tenants are profiled but not cleansed or loaded. The same method applies.
- The load sheets hold values copied from the `Work_` sheets. If the source data changes, the Work_ sheets recalculate and the Reconciliation will show a difference until the load sheets are refreshed.
- South African ID checksum validation (3 invalid IDs) is logged but not automated in the workbook.

## About this project

Built by Tshwanelo Mabote as a practice project for a data migration role. Claude (Anthropic's AI assistant) was used as a guide for formulas and structure and helped complete the load, reconciliation and reporting sheets. The profiling, cleansing and validation were worked through step by step in the workbook.
