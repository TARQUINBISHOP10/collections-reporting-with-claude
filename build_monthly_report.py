"""
Monthly collections report pipeline.

Steps
  1. Load the raw loan-book export.
  2. Clean it and log every fix (data-quality log).
  3. Work out days past due and arrears buckets.
  4. Flag loans that need action, with the reason, and rank them.
  5. Produce the outputs:
       output/monthly_report.xlsx   - management workbook
       output/charts/*.png          - charts for the report / dashboard
       output/report_summary.json   - the numbers Claude uses to write
                                      the executive commentary

Run:  python scripts/build_monthly_report.py
"""
import json
from datetime import date
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent.parent
RAW = ROOT / "data" / "sample_loan_book.csv"
OUT = ROOT / "output"
CHARTS = OUT / "charts"
REPORT_DATE = date(2026, 11, 30)

BUCKETS = ["Current", "1-30 days", "31-60 days", "61-90 days", "90+ days"]
STATUS_MAP = {
    "active": "Active", "actv": "Active",
    "payment plan": "Payment plan", "pmt plan": "Payment plan", "pp": "Payment plan",
    "legal": "Legal", "with attorneys": "Legal",
}

# Arial where installed; Liberation Sans (same metrics as Arial) on Linux.
from matplotlib import font_manager
_installed = {f.name for f in font_manager.fontManager.ttflist}
plt.rcParams["font.family"] = next(
    (f for f in ["Arial", "Liberation Sans"] if f in _installed), "DejaVu Sans")


# ---------------------------------------------------------------- 1. load
def load() -> pd.DataFrame:
    return pd.read_csv(RAW, dtype=str, keep_default_na=False)


# ---------------------------------------------------------------- 2. clean
def clean(df: pd.DataFrame) -> tuple[pd.DataFrame, list[str]]:
    log = []

    before = len(df)
    df = df.drop_duplicates()
    if before - len(df):
        log.append(f"Removed {before - len(df)} duplicate rows (double export).")

    raw_status = df["status"].copy()
    df["status"] = df["status"].str.strip().str.lower().map(STATUS_MAP)
    changed = (raw_status != df["status"]).sum()
    log.append(f"Standardised {changed} status labels to Active / Payment plan / Legal.")

    money_cols = [c for c in df.columns if c.endswith("_zar")]
    text_amounts = df["outstanding_balance_zar"].str.contains("R", na=False).sum()
    for c in money_cols:
        df[c] = pd.to_numeric(df[c].str.replace(r"[R,\s]", "", regex=True))
    if text_amounts:
        log.append(f"Converted {text_amounts} balances stored as text (e.g. 'R 1,234.00') to numbers.")

    df["last_payment_date"] = pd.to_datetime(df["last_payment_date"], errors="coerce")
    missing = df["last_payment_date"].isna().sum()
    if missing:
        log.append(f"{missing} loans have no last-payment date - flagged for the team to fix at source.")

    return df.reset_index(drop=True), log


# ---------------------------------------------------------------- 3. age
def add_ageing(df: pd.DataFrame) -> pd.DataFrame:
    # Days past due is driven by arrears vs instalment (how many instalments missed),
    # the standard way most loan systems age a book.
    months_missed = (df["arrears_zar"] / df["monthly_instalment_zar"]).fillna(0)
    df["days_past_due"] = (months_missed * 30).round().astype(int)

    def bucket(d: int) -> str:
        if d == 0:
            return "Current"
        if d <= 30:
            return "1-30 days"
        if d <= 60:
            return "31-60 days"
        if d <= 90:
            return "61-90 days"
        return "90+ days"

    df["arrears_bucket"] = pd.Categorical(df["days_past_due"].map(bucket), BUCKETS, ordered=True)
    df["days_since_payment"] = (pd.Timestamp(REPORT_DATE) - df["last_payment_date"]).dt.days
    df["ltv"] = (df["outstanding_balance_zar"] / df["security_value_zar"]).round(2)
    return df


# ---------------------------------------------------------------- 4. flags
RULES = [
    # (flag text, test, weight)
    ("90+ days in arrears", lambda r: r.days_past_due > 90, 40),
    ("Payment plan broken", lambda r: r.payment_plan_broken == "Y", 30),
    ("Balance exceeds security value (LTV > 100%)", lambda r: r.ltv > 1.0, 25),
    ("No payment in 60+ days but still marked Active",
     lambda r: r.status == "Active" and (r.days_since_payment or 0) > 60, 20),
    ("Missing last-payment date", lambda r: pd.isna(r.last_payment_date), 5),
]


def add_flags(df: pd.DataFrame) -> pd.DataFrame:
    reasons, scores = [], []
    for r in df.itertuples():
        hit = [(t, w) for t, test, w in RULES if test(r)]
        reasons.append("; ".join(t for t, _ in hit))
        # weight by size so the biggest exposures rise to the top
        size = r.outstanding_balance_zar / df["outstanding_balance_zar"].max()
        scores.append(round(sum(w for _, w in hit) * (0.5 + size), 1))
    df["action_reasons"] = reasons
    df["priority_score"] = scores
    return df


def next_step(reasons: str) -> str:
    if "90+ days" in reasons and "LTV" in reasons:
        return "Escalate to legal; review security valuation"
    if "90+ days" in reasons:
        return "Escalate to legal"
    if "broken" in reasons:
        return "Call borrower within 48h; reinstate or terminate plan"
    if "still marked Active" in reasons:
        return "Correct status; start arrears contact"
    if "LTV" in reasons:
        return "Review security valuation"
    return "Fix data at source"


# ---------------------------------------------------------------- 5a. summary
def summarise(df: pd.DataFrame, log: list[str]) -> dict:
    book = df["outstanding_balance_zar"].sum()
    by_bucket = (df.groupby("arrears_bucket", observed=False)
                   .agg(loans=("loan_id", "count"),
                        balance_zar=("outstanding_balance_zar", "sum"),
                        arrears_zar=("arrears_zar", "sum"))
                   .reset_index())
    by_bucket["share_of_book"] = (by_bucket["balance_zar"] / book).round(4)

    by_segment = (df.groupby("segment")
                    .agg(loans=("loan_id", "count"),
                         balance_zar=("outstanding_balance_zar", "sum"),
                         arrears_zar=("arrears_zar", "sum"))
                    .reset_index())
    by_segment["arrears_ratio"] = (by_segment["arrears_zar"] / by_segment["balance_zar"]).round(4)

    flagged = df[df["action_reasons"] != ""].sort_values("priority_score", ascending=False)

    return {
        "report_date": REPORT_DATE.isoformat(),
        "note": "All figures are synthetic sample data.",
        "loans": int(len(df)),
        "book_balance_zar": round(book, 2),
        "total_arrears_zar": round(df["arrears_zar"].sum(), 2),
        "loans_in_arrears": int((df["days_past_due"] > 0).sum()),
        "share_90_plus": round(df.loc[df["days_past_due"] > 90, "outstanding_balance_zar"].sum() / book, 4),
        "loans_needing_action": int(len(flagged)),
        "flag_counts": {t: int(flagged["action_reasons"].str.contains(t, regex=False).sum())
                        for t, _, _ in RULES},
        "by_bucket": by_bucket.to_dict(orient="records"),
        "by_segment": by_segment.to_dict(orient="records"),
        "top_10_actions": flagged.head(10)[[
            "loan_id", "segment", "outstanding_balance_zar", "days_past_due",
            "ltv", "action_reasons", "next_step"]].to_dict(orient="records"),
        "data_quality_log": log,
    }


# ---------------------------------------------------------------- 5b. charts
NAVY, TEAL, AMBER, RED, GREY = "#1F3A5F", "#2A9D8F", "#E9A23B", "#C0392B", "#8A94A6"


def rand_m(x: float) -> str:
    return f"R{x / 1e6:,.1f}m"


def charts(df: pd.DataFrame, s: dict) -> None:
    CHARTS.mkdir(parents=True, exist_ok=True)

    b = pd.DataFrame(s["by_bucket"])
    fig, ax = plt.subplots(figsize=(8, 4.2))
    colours = [TEAL, GREY, AMBER, "#D9822B", RED]
    bars = ax.bar(b["arrears_bucket"].astype(str), b["balance_zar"] / 1e6, color=colours)
    for bar, n in zip(bars, b["loans"]):
        ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height(), f"{n} loans",
                ha="center", va="bottom", fontsize=9)
    ax.set_title("Outstanding balance by arrears bucket (R million)", loc="left", fontsize=12, fontweight="bold")
    ax.set_ylabel("R million")
    ax.spines[["top", "right"]].set_visible(False)
    fig.tight_layout()
    fig.savefig(CHARTS / "arrears_buckets.png", dpi=160)
    plt.close(fig)

    seg = pd.DataFrame(s["by_segment"]).sort_values("arrears_ratio")
    fig, ax = plt.subplots(figsize=(8, 3.2))
    ax.barh(seg["segment"], seg["arrears_ratio"] * 100, color=NAVY)
    for y, v in enumerate(seg["arrears_ratio"] * 100):
        ax.text(v, y, f" {v:.1f}%", va="center", fontsize=9)
    ax.set_title("Arrears as % of balance, by segment", loc="left", fontsize=12, fontweight="bold")
    ax.spines[["top", "right"]].set_visible(False)
    ax.set_xlabel("%")
    fig.tight_layout()
    fig.savefig(CHARTS / "arrears_by_segment.png", dpi=160)
    plt.close(fig)

    flagged = df[df["action_reasons"] != ""]
    counts = {t: flagged["action_reasons"].str.contains(t, regex=False).sum() for t, _, _ in RULES}
    c = pd.Series(counts).sort_values()
    fig, ax = plt.subplots(figsize=(8, 3.4))
    ax.barh(c.index, c.values, color=AMBER)
    for y, v in enumerate(c.values):
        ax.text(v, y, f" {v}", va="center", fontsize=9)
    ax.set_title("Why loans were flagged for action", loc="left", fontsize=12, fontweight="bold")
    ax.spines[["top", "right"]].set_visible(False)
    fig.tight_layout()
    fig.savefig(CHARTS / "action_reasons.png", dpi=160)
    plt.close(fig)


# ---------------------------------------------------------------- 5c. excel
ARIAL = "Arial"
HEAD_FILL = PatternFill("solid", fgColor="1F3A5F")
THIN = Side(style="thin", color="D0D5DD")


def write_table(ws, df: pd.DataFrame, start_row: int, money: set, pct: set, title: str | None = None):
    r = start_row
    if title:
        ws.cell(r, 2, title).font = Font(name=ARIAL, bold=True, size=12, color="1F3A5F")
        r += 1
    for j, col in enumerate(df.columns, start=2):
        c = ws.cell(r, j, col.replace("_zar", " (R)").replace("_", " ").capitalize())
        c.font = Font(name=ARIAL, bold=True, color="FFFFFF")
        c.fill = HEAD_FILL
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for row in df.itertuples(index=False):
        r += 1
        for j, (col, val) in enumerate(zip(df.columns, row), start=2):
            if isinstance(val, pd.Timestamp):
                val = val.date()
            c = ws.cell(r, j, None if (isinstance(val, float) and pd.isna(val)) else val)
            c.font = Font(name=ARIAL)
            c.border = Border(bottom=THIN)
            if col in money:
                c.number_format = '"R" #,##0'
            elif col in pct:
                c.number_format = "0.0%"
    return r + 2


def set_widths(ws, widths: dict):
    ws.column_dimensions["A"].width = 10  # empty white spacer column
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


def excel(df: pd.DataFrame, s: dict) -> None:
    wb = Workbook()

    # Summary
    ws = wb.active
    ws.title = "Summary"
    ws.sheet_view.showGridLines = False
    ws.cell(2, 2, "Monthly collections report").font = Font(name=ARIAL, bold=True, size=16, color="1F3A5F")
    ws.cell(3, 2, f"Report date {s['report_date']}  |  Synthetic sample data").font = Font(name=ARIAL, italic=True, color="667085")
    kpis = [
        ("Loans", s["loans"], "#,##0"),
        ("Book balance", s["book_balance_zar"], '"R" #,##0'),
        ("Total arrears", s["total_arrears_zar"], '"R" #,##0'),
        ("Loans in arrears", s["loans_in_arrears"], "#,##0"),
        ("Share of book 90+ days", s["share_90_plus"], "0.0%"),
        ("Loans needing action", s["loans_needing_action"], "#,##0"),
    ]
    for i, (label, val, fmt) in enumerate(kpis, start=5):
        ws.cell(i, 2, label).font = Font(name=ARIAL)
        c = ws.cell(i, 3, val)
        c.font = Font(name=ARIAL, bold=True)
        c.number_format = fmt
    r = 12
    r = write_table(ws, pd.DataFrame(s["by_bucket"]), r,
                    {"balance_zar", "arrears_zar"}, {"share_of_book"}, "Arrears buckets")
    r = write_table(ws, pd.DataFrame(s["by_segment"]), r,
                    {"balance_zar", "arrears_zar"}, {"arrears_ratio"}, "By segment")
    ws.cell(r, 2, "Data-quality log").font = Font(name=ARIAL, bold=True, size=12, color="1F3A5F")
    for line in s["data_quality_log"]:
        r += 1
        ws.cell(r, 2, "• " + line).font = Font(name=ARIAL)
    set_widths(ws, {"B": 28, "C": 16, "D": 18, "E": 16, "F": 14})

    # Action list
    ws = wb.create_sheet("Action list")
    ws.sheet_view.showGridLines = False
    acts = (df[df["action_reasons"] != ""]
            .sort_values("priority_score", ascending=False)
            [["loan_id", "borrower", "segment", "status", "outstanding_balance_zar", "arrears_zar",
              "days_past_due", "ltv", "action_reasons", "next_step", "priority_score"]])
    write_table(ws, acts, 2, {"outstanding_balance_zar", "arrears_zar"}, {"ltv"},
                "Loans needing action, highest priority first")
    set_widths(ws, {"B": 10, "C": 22, "D": 16, "E": 13, "F": 16, "G": 14,
                    "H": 10, "I": 8, "J": 48, "K": 40, "L": 10})
    ws.freeze_panes = "C4"

    # Clean data
    ws = wb.create_sheet("Clean data")
    ws.sheet_view.showGridLines = False
    cols = ["loan_id", "borrower", "segment", "region", "status", "outstanding_balance_zar",
            "monthly_instalment_zar", "arrears_zar", "days_past_due", "arrears_bucket",
            "last_payment_date", "security_value_zar", "ltv"]
    out = df[cols].copy()
    out["arrears_bucket"] = out["arrears_bucket"].astype(str)
    write_table(ws, out, 2, {"outstanding_balance_zar", "monthly_instalment_zar",
                             "arrears_zar", "security_value_zar"}, {"ltv"}, "Cleaned loan book")
    set_widths(ws, {get_column_letter(i): 16 for i in range(2, 2 + len(cols))})
    ws.freeze_panes = "C4"

    wb.save(OUT / "monthly_report.xlsx")


# ---------------------------------------------------------------- main
def main():
    df, log = clean(load())
    df = add_ageing(df)
    df = add_flags(df)
    df["next_step"] = df["action_reasons"].map(lambda x: next_step(x) if x else "")
    s = summarise(df, log)

    OUT.mkdir(exist_ok=True)
    (OUT / "report_summary.json").write_text(json.dumps(s, indent=2, default=str))
    charts(df, s)
    excel(df, s)
    print(f"Loans: {s['loans']} | Book: {rand_m(s['book_balance_zar'])} | "
          f"Arrears: {rand_m(s['total_arrears_zar'])} | Need action: {s['loans_needing_action']}")
    print("Outputs written to", OUT)


if __name__ == "__main__":
    main()
