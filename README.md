# Production Traceability & Energy Data Portal

A Django/PostgreSQL production control and lot traceability portal for food manufacturing—capturing output, material consumption, waste, downtime, and mass balance to provide the operational data layer for **ISO 50001** energy management and **Specific Energy Consumption (SEC)** analysis.

## Live Interactive Demo
👉 **[Launch Demo](https://mahdi9473.github.io/Production-Traceability-Energy-Data-Portal/)**

## Key Features
- **Supervisor Panel:** Define production orders (lots), target cartons, and warehouse input batches.
- **Operator Shift Logging:** Product-aware forms (dates, raisins, barberries), material traceability, waste/rejects tracking, and runtime/downtime logging.
- **Mass Balance & Energy Readiness:** Multi-sheet Excel export including `Traceability`, `Fact_Lots_Balance` (yield & hidden loss), and `Energy & Efficiency` (prepared for `kWh` and `kWh/Kg` SEC integration).
- **Audit Trail:** Soft-voiding with mandatory reason instead of hard deletion.

## Tech Stack
- **Production Version:** Django, PostgreSQL, Pandas, OpenPyXL, Tailwind CSS
- **GitHub Pages Demo:** Standalone HTML/JS (`index.html`) with `localStorage` and SheetJS (`.xlsx` export)
