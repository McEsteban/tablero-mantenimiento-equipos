# Equipment Maintenance Dashboard

Interactive dashboard for industrial maintenance management: preventive and corrective work orders,
**downtime**, costs, schedule compliance and **failure frequency by equipment** (MTBF).
It reads the Excel report exported by the maintenance management system directly.

[![Tests](https://github.com/McEsteban/tablero-mantenimiento-equipos/actions/workflows/pruebas.yml/badge.svg)](https://github.com/McEsteban/tablero-mantenimiento-equipos/actions/workflows/pruebas.yml)
![Python](https://img.shields.io/badge/Python-3.10+-3776AB?logo=python&logoColor=white)
![Streamlit](https://img.shields.io/badge/Streamlit-1.50+-FF4B4B?logo=streamlit&logoColor=white)
![pandas](https://img.shields.io/badge/pandas-2-150458?logo=pandas&logoColor=white)
![Plotly](https://img.shields.io/badge/Plotly-interactive%20charts-3F4F75?logo=plotly&logoColor=white)

<p align="center"><img src="docs/tablero.png" width="900" alt="Overview with fictitious data"></p>

> The included data is **100% fictitious** and is generated with `data/generar_datos_demo.py`.
> No equipment, plant or person corresponds to reality.

---

## What it shows

| Section | Content |
|---|---|
| **Overview** | Total, approved, executed-not-approved and overdue orders · orders by status, maintenance type, work center and asset type · trend over the last 12 months. |
| **Downtime and costs** | Downtime hours and days, total and average cost · time distribution · top 10 equipment by downtime · schedule compliance · orders with a cost. |
| **By maintenance type** | Statuses, most serviced equipment, times and costs for a chosen type. |
| **By equipment** | Full order history for a piece of equipment. |
| **Failure frequency** | Equipment with the most failures · **average days between failures** · corrective and preventive history per equipment. |
| **Data** | Full filtered table with CSV download. |

### How it handles the data
- The report has **several rows per order** (one per activity): the dashboard groups them into a single order.
- Downtime and costs are computed by default **only with orders that were actually executed**
  (Approved / Executed, not approved); a checkbox lets you include all of them.
- Out-of-range dates (for example, mistyped years) are discarded before computing durations and deviations.

---

## How to run it

```bash
python -m venv .venv
.venv\Scripts\activate                 # Linux/macOS: source .venv/bin/activate
pip install -r requirements.txt
streamlit run app/app.py               # opens http://localhost:8501
```

The repository already includes `data/mantenimiento_demo.xlsx`. To generate another fictitious dataset:
```bash
python data/generar_datos_demo.py --ordenes 6000 --semilla 7
```

### Using it with real data
Put the exported report (`.xls` or `.xlsx`, title in row 1 and headers in row 3) in `data/`. Reports from the original
Spanish-language system are accepted as they are: headers, statuses and maintenance types are mapped to English on load.
The dashboard picks **the most recent file** and refreshes every 15 minutes (or with "🔄 Refresh now").
The `.gitignore` prevents committing any Excel file in `data/` other than the demo one.

## Tests
```bash
pytest -q        # loads the dashboard headlessly and goes through every option looking for errors
```

---

*Author: Esteban Mayorga Castro*
