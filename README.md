# Sabang superior micro-enterprise registry — audit code

Code and aggregate outputs for:

> Maulana, H. F., Ajalia, C. N., Ramiady, L., & Pristiwa, N. (2026).
> *Can an Administrative Registry Support Digital Empowerment Policy? An Audit of the
> Superior Micro-Enterprise Registry in Sabang, Indonesia.*
> Jurnal Ilmiah Ekonomi, Manajemen dan Bisnis (EKMABIS).

## What is here

`registry_audit.py` takes the registry workbook as received from the municipal
government of Sabang and regenerates every aggregate reported in the article.

| Output in `derived/` | What it contains |
|---|---|
| `completeness.csv` | Share present for each of the fourteen fields (Table 3) |
| `associations.csv` | The three 2×2 tables with OR, RR, φ, Yates χ², Fisher p (Table 4) |
| `geocoding_by_tenant_strata.csv` | Stratum counts and the Mantel–Haenszel odds ratio |
| `merge_audit.csv` | Duplicate check and the worksheet-to-worksheet match |
| `placeholder_inventory.csv` | Every placeholder token found in the file |
| `coordinate_check.csv` | Coordinate parsing and the municipal-boundary check |
| `channel_structure.csv` | How the three channel tick-boxes are actually used |
| `sector_crosstab.csv` | The two line-of-business vocabularies against each other |

## What is not here

**The record-level registry is not redistributed.** It carries business contact
numbers and the names of responsible persons. It was supplied by the municipal
government of Sabang under the cooperation agreement with the Faculty of
Economics and Business, Universitas Muhammadiyah Aceh, for research use, and
redistribution is not covered by that agreement. The aggregates in `derived/`
are sufficient to reproduce every published number.

Researchers who need the record-level file should approach the municipal
government of Sabang directly.

## Running it

```bash
pip install openpyxl scipy
python registry_audit.py path/to/DATA_UMKM_UNGGUL_2026.xlsx --out derived
```

Tested on Python 3.11 and 3.13 with openpyxl 3.1 and SciPy 1.11.

A small synthetic fixture is included so the code path can be exercised without
the real file:

```bash
python registry_audit.py tests/fixture.xlsx --out /tmp/fixture_out
```

The fixture contains invented records. Its numbers are meaningless; it exists
only to show the script runs end to end.

## Decisions a reader should know about

- **φ is computed without the continuity correction.** The conference version of
  this article reported φ derived from the Yates-corrected statistic (0.535 and
  0.448); those values are superseded by 0.552 and 0.468.
- **Confidence intervals are Woolf (log) intervals**, not exact intervals. With
  cells as small as three records they are approximate, and the article says so.
- **The municipal boundary check** uses a bounding box (5.70–5.95 °N,
  95.15–95.40 °E) rather than the administrative polygon. Every coordinate in the
  file falls well inside it, so a polygon test would not change any result.
- **The two worksheets are row-aligned copies** of the same 115 records. The merge
  code is retained because it documents what was checked, not because the file
  required reconciliation.
- **The two line-of-business vocabularies are not harmonised.** They agree on
  19 of 115 records. Harmonising them would require a judgement the registry does
  not record, so both are reported as they stand.

## Licence

Code: MIT (see `LICENSE`). Aggregate outputs in `derived/`: CC BY 4.0.
