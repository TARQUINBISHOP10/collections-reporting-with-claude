---
name: monthly-collections-report
description: Run the monthly collections report - clean the loan-book export, build the workbook and charts, and draft the executive commentary for review.
---

# Monthly collections report

Use this skill when asked to produce or refresh the monthly collections
report from a new loan-book export.

## Steps

1. **Check the input.** Confirm the new export is saved as
   `data/sample_loan_book.csv` (or ask for the file) and has the expected
   columns: loan_id, segment, status, outstanding_balance_zar,
   monthly_instalment_zar, arrears_zar, last_payment_date,
   security_value_zar, payment_plan_broken. Stop and report any missing
   column - do not guess.

2. **Run the pipeline.**
   `python scripts/build_monthly_report.py`
   It writes `output/monthly_report.xlsx`, the charts in `output/charts/`
   and `output/report_summary.json`.

3. **Review the data-quality log** in `report_summary.json`. If more than
   5% of loans have missing or unreadable values, tell the user before
   going further.

4. **Draft the commentary** using `claude/monthly_commentary_prompt.md`
   and the JSON summary. Save it as `output/executive_commentary.md`.

5. **Check before handing over.** Every number in the commentary must
   match the JSON. List any figure you calculated yourself. Never send the
   report on - a person reviews and approves it first.

## Guardrails

- Never put borrower names in the commentary; use loan IDs.
- Flags and next steps are suggestions for the collections team. Legal
  escalation is a human decision.
