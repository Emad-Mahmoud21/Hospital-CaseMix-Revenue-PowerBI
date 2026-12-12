# 📊 Hospital Case-Mix & Revenue Dashboard (Power BI)

> **Graduation Project (Data-Analysis part)** — AI Diploma, Instant Software Solutions.
> AI part: [CareScreen-AI](https://github.com/Emad-Mahmoud21/CareScreen-AI)

Turning a monthly spreadsheet of **500 patient cases** into a 2-page Power BI dashboard that shows management not only *who* was treated, but *what the business earns and where beds are lost* — built from a formal BRD.

## What I did
- **Data cleansing (Power Query):** handled 238 missing discharge times, 72 blank insurance plans (charity / self-pay) and reused case numbers — every gap labelled with a data-quality flag, no rows deleted.
- **Data model:** star schema — `Fact_Cases` + `Dim_Date`, `Dim_Doctor`, `Dim_Specialty`, `Dim_Payer`, `Dim_CaseType`.
- **69 DAX measures** in folders: Volume, Clinical Quality, Financial, Time Intelligence, KPI labels.
- **Row-level security:** doctor names visible to *Management* role only.
- **Dashboard:** 2 pages (Operational Overview · Financial & Clinical Quality), 12 KPIs, 12 visuals, 5 global slicers, custom theme & icons.
- Report/model definition generated as code (PBIP) — see `scripts/`.

## Key insights
- **28% of cases (inpatient) bring 93% of revenue** — one inpatient case ≈ 53 outpatient visits.
- Only **46%** of discharges happen before noon → beds freed late in the day.
- Top 3 specialties earn **46%** of revenue; one insurer pays **41%** of the bill (concentration risk).
- Case-mix index is almost identical across specialties (1.01–1.06) → revenue gaps come from case type & volume, not patient complexity.

## Repository
```
HospitalCaseMix.pbix   # Power BI report
data/                  # source data (500 cases)
docs/BRD.pdf           # business requirements document
scripts/               # Python scripts generating the PBIP model & report
```

## Tools
Power BI · Power Query · DAX · Star-schema modelling · RLS · Python

---
**Author:** Emad Mahmoud · [LinkedIn](https://www.linkedin.com/in/emad-mahmoud-09ab0a28a) · [GitHub](https://github.com/Emad-Mahmoud21)
