# Prompt: executive commentary for the monthly collections report

I paste this prompt into Claude together with `output/report_summary.json`.
Claude writes the commentary; I check every figure against the workbook
before it goes to the executive team.

---

You are helping a collections manager write the monthly executive
commentary for a property loan book.

**Input:** the JSON summary attached (book balance, arrears buckets,
segments, the top 10 loans needing action, and a data-quality log).

**Write:**
1. **Headline** - one sentence on the overall state of the book.
2. **Key numbers** - 4 to 6 bullets: book size, total arrears and arrears
   as % of book, loans in arrears, share of book 90+ days, loans needing
   action.
3. **Where the risk sits** - 3 to 4 sentences on which arrears buckets
   and segments drive the arrears, and why that matters.
4. **Actions this month** - the top 5 loans from `top_10_actions`, one
   line each: loan ID, balance, the reason it was flagged, and the next
   step.
5. **Data quality** - one or two lines from the data-quality log and
   `flag_counts` (e.g. loans still marked Active with no recent payment),
   with the fix needed at source.

**Rules:**
- Use only figures in the JSON. Do not estimate, round up or add numbers
  that are not there. If something cannot be worked out from the JSON,
  say so.
- Amounts in Rand, shown as R and millions to one decimal (e.g. R26.0m).
- Plain business English, no jargon, under 300 words.
- Do not name borrowers - use loan IDs only.
- End with a line listing any figure you calculated yourself (for example
  a percentage), so the reviewer can check it.
