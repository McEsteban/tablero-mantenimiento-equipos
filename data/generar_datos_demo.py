"""
Generates a FICTITIOUS maintenance work order report with the same layout a maintenance management
system exports (title in the first row, headers in the third row and several activity rows per order),
to test the dashboard.

No equipment, plant or person corresponds to real companies or people.

Usage:  python data/generar_datos_demo.py              (creates data/mantenimiento_demo.xlsx)
        python data/generar_datos_demo.py --ordenes 6000 --semilla 7
"""
import argparse
import random
from datetime import datetime, timedelta
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

COLUMNS = [
    "Code", "Equipment", "Asset type", "Work centers", "Process", "Owner", "Maintenance name",
    "Maintenance type", "Scheduled start", "Scheduled end", "Status",
    "Actual start", "Actual end", "Downtime (days)", "Downtime (hours)", "Cost",
    "Received by", "Reception date", "Generated waste", "Approved", "Maintenance milestone", "", " ",
    "Waste management owner", "Activity", "Assignee", "Result", "Other results",
]

# Fictitious asset catalog: (code prefix, name, asset type, quantity)
ASSETS = [
    ("INF", "Cold room", "FACILITY", 12), ("INF", "Process area", "FACILITY", 8),
    ("INF", "Electrical system", "FACILITY", 6), ("INF", "Steam network", "FACILITY", 3),
    ("AC", "Air conditioner", "EQUIPMENT", 14), ("CMP", "Air compressor", "EQUIPMENT", 4),
    ("CAL", "Boiler", "EQUIPMENT", 2), ("MON", "Forklift", "EQUIPMENT", 5),
    ("PAS", "Pasteurizer", "MACHINERY", 2), ("MAR", "Cooking kettle", "MACHINERY", 6),
    ("EMP", "Vacuum packer", "MACHINERY", 5), ("BAN", "Conveyor belt", "MACHINERY", 7),
    ("MOL", "Mill", "MACHINERY", 3), ("BAL", "Scale", "MEASUREMENT", 14), ("TER", "Thermometer", "MEASUREMENT", 12),
    ("PHM", "pH meter", "MEASUREMENT", 4),
]
WORK_CENTERS = [("Main plant", 60), ("North plant", 30), ("Offices", 10)]
MAINT_TYPES = [("Planned preventive maintenance", 41), ("Electromechanical corrective maintenance", 22),
               ("Installation maintenance", 19), ("Verification", 13), ("Palliative preventive maintenance", 3),
               ("Operational corrective maintenance", 1), ("Temporary repair", 1), ("Calibration", 1)]
STATUSES = [("Approved", 44), ("Executed, not approved", 39), ("Approved (executed off schedule)", 10),
            ("Executed, not approved (executed off schedule)", 4), ("Overdue", 3), ("Scheduled", 1)]
TECHNICIANS = ["Technician A. Ramírez", "Technician B. Solano", "Technician C. Mora", "Technician D. Quesada",
               "Technician E. Arias", "Technician F. Brenes"]
OWNERS = ["Maintenance management", "Production management", "Quality management", "Logistics management",
          "Administration"]
ACTIVITIES = {
    "Preventive": ["Visual inspection", "General cleaning", "Lubrication", "Bolt tightening",
                   "Electrical connection check", "Functional test"],
    "Corrective": ["Failure diagnosis", "Spare part replacement", "Motor repair", "Gasket replacement",
                   "Functional test"],
    "Verification": ["Check against reference standard", "Reading log", "Reading adjustment"],
}


def pick(rnd, pairs):
    values, weights = zip(*pairs)
    return rnd.choices(values, weights=weights, k=1)[0]


def catalog():
    equipment = []
    for prefix, name, asset_type, n in ASSETS:
        for k in range(1, n + 1):
            equipment.append((f"{prefix}-{k:02d}", f"{name} #{k}", asset_type))
    return equipment


def generar(ordenes: int, semilla: int) -> pd.DataFrame:
    rnd = random.Random(semilla)
    equipment = catalog()
    today = datetime.now().replace(second=0, microsecond=0)
    start = today - timedelta(days=540)
    rows = []
    for _ in range(ordenes):
        code, item, asset_type = rnd.choice(equipment)
        maint_type = pick(rnd, MAINT_TYPES)
        if asset_type == "MEASUREMENT" and rnd.random() < 0.7:
            maint_type = rnd.choice(["Verification", "Calibration"])
        status = pick(rnd, STATUSES)
        sched_start = start + timedelta(days=rnd.randint(0, 560))
        sched_end = sched_start + timedelta(days=rnd.choice([0, 1, 2, 7, 14, 30]))
        executed = status not in ("Overdue", "Scheduled")
        off_schedule = "off schedule" in status
        actual_start = sched_start + timedelta(days=rnd.randint(3, 25) if off_schedule else rnd.randint(-1, 2),
                                               hours=rnd.randint(7, 16), minutes=rnd.randint(0, 59))
        corrective = "corrective" in maint_type or maint_type == "Temporary repair"
        hours = (rnd.choice([1, 2, 3, 4, 6, 8, 12, 24, 48, 72]) if corrective else rnd.choice([0, 0, 1, 1, 2, 3])) if executed else 0
        actual_end = actual_start + timedelta(hours=hours, minutes=rnd.randint(5, 50))
        cost = round(rnd.uniform(15, 400), 2) if corrective and executed and rnd.random() < 0.15 else 0
        kind = "Corrective" if corrective else ("Verification" if maint_type in ("Verification", "Calibration") else "Preventive")
        acts = rnd.sample(ACTIVITIES[kind], k=rnd.randint(2, min(4, len(ACTIVITIES[kind]))))
        technician = rnd.choice(TECHNICIANS)
        header = {
            "Code": code, "Equipment": item, "Asset type": asset_type, "Work centers": pick(rnd, WORK_CENTERS),
            "Process": "MAINTENANCE MANAGEMENT", "Owner": rnd.choice(OWNERS),
            "Maintenance name": f"{maint_type} - {item}", "Maintenance type": maint_type,
            "Scheduled start": sched_start, "Scheduled end": sched_end, "Status": status,
            "Actual start": actual_start if executed else None, "Actual end": actual_end if executed else None,
            "Downtime (days)": hours // 24, "Downtime (hours)": hours, "Cost": cost,
            "Received by": rnd.choice(OWNERS) if executed else None,
            "Reception date": (actual_end + timedelta(hours=rnd.randint(1, 48))) if executed else None,
            "Generated waste": "YES" if rnd.random() < 0.01 else "NO", "Approved": "YES" if status.startswith("Approved") else "NO",
            "Maintenance milestone": None, "Waste management owner": None,
        }
        for j, act in enumerate(acts):
            row = dict(header) if j == 0 else {}
            row.update({"Activity": act, "Assignee": technician,
                        "Result": ("Done" if executed else "Pending"), "Other results": None})
            rows.append(row)
    return pd.DataFrame(rows, columns=COLUMNS)


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--ordenes", type=int, default=3500, help="number of work orders")
    ap.add_argument("--semilla", type=int, default=2026, help="random seed")
    a = ap.parse_args()
    destino = Path(__file__).parent / "mantenimiento_demo.xlsx"
    generar(a.ordenes, a.semilla).to_excel(destino, index=False, startrow=2)
    # Title in the first row, like the system's original report
    wb = load_workbook(destino)
    wb.active["B1"] = "R1 - EQUIPMENT MAINTENANCE REPORT (FICTITIOUS DATA)"
    wb.save(destino)
    print(f"{a.ordenes} fictitious work orders saved to {destino}")
