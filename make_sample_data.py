"""
Creates a made-up loan book for this project.

Every name, loan and amount here is synthetic. No real borrower,
lender or client data is used anywhere in this repository.

The data is deliberately a little messy (duplicate rows, inconsistent
status labels, missing dates, amounts stored as text) because real
operational exports usually are - cleaning it is part of the workflow.
"""
import random
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

random.seed(42)

REPORT_DATE = date(2026, 11, 30)
OUT = Path(__file__).resolve().parent.parent / "data" / "sample_loan_book.csv"

SEGMENTS = ["Residential", "Commercial", "Arrear levy loan"]
REGIONS = ["Gauteng", "Western Cape", "KwaZulu-Natal", "Eastern Cape"]
STATUS_VARIANTS = {
    "Active": ["Active", "active", "ACTIVE ", "Actv"],
    "Payment plan": ["Payment plan", "payment plan", "Pmt Plan", "PP"],
    "Legal": ["Legal", "legal", "With attorneys", "LEGAL"],
}
FIRST = ["Sipho", "Anna", "Johan", "Thandi", "Pieter", "Lerato", "David", "Nomsa",
         "Karin", "Bongani", "Ruan", "Zanele", "Michael", "Ayesha", "Themba", "Elsa"]
LAST = ["Dlamini", "van der Merwe", "Naidoo", "Botha", "Mokoena", "Smith",
        "Khumalo", "Pretorius", "Nel", "Ndlovu", "Jacobs", "Pillay"]


def pick_days_past_due() -> int:
    r = random.random()
    if r < 0.55:
        return 0
    if r < 0.70:
        return random.randint(1, 30)
    if r < 0.80:
        return random.randint(31, 60)
    if r < 0.87:
        return random.randint(61, 90)
    return random.randint(91, 540)


rows = []
for i in range(1, 221):
    segment = random.choices(SEGMENTS, weights=[5, 2, 3])[0]
    principal = round(random.uniform(150_000, 4_500_000 if segment == "Commercial" else 1_800_000), -3)
    dpd = pick_days_past_due()
    instalment = round(principal * random.uniform(0.015, 0.03), -2)
    arrears = round(instalment * (dpd / 30), 2) if dpd else 0.0
    balance = round(principal * random.uniform(0.35, 1.05), 2)

    if dpd > 120:
        status = "Legal"
    elif dpd > 30 and random.random() < 0.5:
        status = "Payment plan"
    else:
        status = "Active"

    last_payment = REPORT_DATE - timedelta(days=dpd + random.randint(0, 25))
    ltv = round(random.uniform(0.35, 1.15), 2)

    rows.append({
        "loan_id": f"LN-{i:04d}",
        "borrower": f"{random.choice(FIRST)} {random.choice(LAST)}",
        "segment": segment,
        "region": random.choice(REGIONS),
        "status": random.choice(STATUS_VARIANTS[status]),
        "outstanding_balance_zar": balance,
        "monthly_instalment_zar": instalment,
        "arrears_zar": arrears,
        "last_payment_date": last_payment.isoformat(),
        "security_value_zar": round(balance / ltv, -3),
        "payment_plan_broken": "Y" if status == "Payment plan" and random.random() < 0.35 else "N",
    })

df = pd.DataFrame(rows)

# --- make it realistically messy -------------------------------------------
# missing last-payment dates
for idx in random.sample(range(len(df)), 6):
    df.loc[idx, "last_payment_date"] = ""
# amounts exported as text with thousands separators
df["outstanding_balance_zar"] = df["outstanding_balance_zar"].astype(object)
for idx in random.sample(range(len(df)), 10):
    df.loc[idx, "outstanding_balance_zar"] = f"R {df.loc[idx, 'outstanding_balance_zar']:,.2f}"
# duplicate rows from a double export
df = pd.concat([df, df.sample(5, random_state=1)], ignore_index=True)

OUT.parent.mkdir(parents=True, exist_ok=True)
df.to_csv(OUT, index=False)
print(f"Wrote {len(df)} rows to {OUT}")
