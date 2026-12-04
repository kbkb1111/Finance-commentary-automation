---
name: gl-monthly-commentary
description: Builds the monthly "Checks and Commentary Review" sheet for a GL combo extract workbook (sheets Combo_Summary, Ledger_Dump, Parameters) - reconciles Combo_Summary to Ledger_Dump, flags combos whose EUR movement exceeds the materiality threshold, calculates FX translation, and writes a one-line client-level commentary for each flagged combo. Use when the user asks for GL / month-end / variance / movement commentary on a GL combo extract, or names a file like GL_Combo_Extract_*.xlsx.
---

# GL Monthly Commentary

Produces a copy of the monthly GL combo extract with a new first sheet, **Checks and Commentary Review**. The input file is never changed.

## Steps

1. **Find the input file.** Use the file the user named. If none was named, look for `GL_Combo_Extract_*.xlsx` in the working folder. If there are several or none, ask the user which one to use.

2. **Run the script** (use `py`; fall back to `python` if `py` is not found):
   ```
   py "<this skill folder>/scripts/gl_commentary.py" "<input.xlsx>"
   ```
   - The output goes next to the input as `<input name>_commentary.xlsx`. Use `--out "<path>"` to save it somewhere else.
   - A full-size file takes about a minute to run.

3. **Act on the exit code:**
   | Exit | Meaning | What to do |
   |---|---|---|
   | 0 | Success | Go to step 4 |
   | 2 | No threshold found in Parameters | **Ask the user** for the materiality threshold in EUR (use AskUserQuestion), then rerun with `--threshold <amount>`. Never guess. |
   | 3 | FX rate missing for a currency | **Ask the user** for the EUR-per-unit rate for each listed currency at both month-ends, then rerun with `--fx CCY=<prior rate>:<current rate>` (once per currency). Never guess. |
   | 4 | Layout problem (missing sheet or column, not exactly two months) | Tell the user in plain words what is missing. Don't try to fix the file. |
   | 5 | Output could not be saved | Ask the user to close the output file in Excel, then rerun. |

4. **Report back** to the user from the RUN SUMMARY the script prints:
   - output file path
   - months compared
   - combos: Match / Unmatched count (list any Unmatched combos)
   - threshold, and where it came from (Parameters or the user)
   - number of combos above the threshold (comments written)
   - 2–3 example comments from the largest movements

## What the review sheet contains
- All Combo_Summary columns.
- Ledger totals for both months (SUMIFS formulas on Ledger_Dump).
- **Reconciliation status**: Match / Unmatched (tolerance EUR 0.01).
- **Threshold (EUR)**: a formula pointing to the Parameters cell, or the value the user gave.
- **Above threshold (Y/N)**: Y when the movement is above +threshold or below −threshold.
- **FX translation (EUR)**: for the whole combo, the prior-month TCY balance × (current rate − prior rate).
- **Commentary**: filled only for Y combos. The rules are in [references/commentary_rules.md](references/commentary_rules.md).

## Rules
- Never edit the input workbook, and never overwrite it.
- Don't rewrite or "improve" the generated comments unless the user asks. The amounts in them are calculated to add up exactly.
- If the user changes the threshold in Parameters after the run, the Y/N column updates in Excel but the comments don't, so rerun the skill.
- Don't hard-code months, combo counts, the threshold or currencies. The script reads them from each file.
