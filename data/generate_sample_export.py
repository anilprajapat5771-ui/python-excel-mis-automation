"""
Creates a synthetic CRM booking export for a real-estate sales team,
in the messy shape such exports usually come in (mixed-case values,
extra spaces, blank rows, cancelled bookings).

All names and numbers are randomly generated.

Usage:  python data/generate_sample_export.py
"""
import csv
import random
from datetime import date, timedelta
from pathlib import Path

random.seed(7)
OUT = Path(__file__).parent / "raw_crm_export.csv"

PROJECTS = {"Green Valley Residency": 8_500_000, "Skyline Towers": 12_000_000,
            "Palm Court Villas": 21_000_000, "Metro Studio Homes": 4_200_000}
TEAMS = {
    "TL Rohit": ["RM Aman", "RM Priya", "RM Sahil"],
    "TL Neha": ["RM Karan", "RM Isha", "RM Vivek"],
    "TL Arjun": ["RM Pooja", "RM Rahul"],
}
PARTNERS = [f"CP-{i:03d}" for i in range(1, 41)]
STATUSES = ["Booked"] * 8 + ["Cancelled"] + ["Agreement Done"] * 3

rows = []
start = date(2026, 11, 1)
for i in range(1, 181):
    tl = random.choice(list(TEAMS))
    rm = random.choice(TEAMS[tl])
    project = random.choice(list(PROJECTS))
    channel = random.choice(["Direct", "Channel Partner", "Channel Partner"])
    value = round(PROJECTS[project] * random.uniform(0.85, 1.25), -3)
    rows.append({
        "Booking ID": f"BK{26000 + i}",
        "Booking Date": (start + timedelta(days=random.randint(0, 29))).strftime("%d-%m-%Y"),
        "Project": project if random.random() > 0.1 else project.upper() + "  ",
        "Source": channel if random.random() > 0.1 else channel.lower(),
        "Channel Partner": random.choice(PARTNERS) if channel == "Channel Partner" else "",
        "RM": rm,
        "TL": tl,
        "Units": 1,
        "Booking Value": value,
        "Status": random.choice(STATUSES),
    })
    if random.random() < 0.03:          # stray blank rows, as in real exports
        rows.append({k: "" for k in rows[-1]})

with open(OUT, "w", newline="") as f:
    w = csv.DictWriter(f, fieldnames=rows[0].keys())
    w.writeheader()
    w.writerows(rows)

print(f"{len(rows)} rows written to {OUT}")
