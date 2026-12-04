# Implementation plan – GL Monthly Commentary

## Approach
- **Calculator and filing are one Python script** (`scripts/gl_commentary.py`). Because the comment is a fixed one-line format, the script writes it directly, so every number is calculated and adds up exactly.
- **SKILL.md** tells Claude when to use the skill, how to run the script, and what to do when the script stops (ask the user for a threshold or FX rate).

## Script flow
1. Read Combo_Summary, Ledger_Dump and Parameters. Columns are found by their headings, not by position.
2. Months: the two Period values in Ledger_Dump, sorted by date (earlier = prior).
3. Threshold: search Parameters for "absolute movement", then "threshold"; use the first positive number on that row. If none is found, exit code 2 (ask the user).
4. FX: the table under the "Currency" heading; the date columns are matched to the months. A missing rate gives exit code 3 (ask the user).
5. Reconciliation: Combo_Summary vs the Ledger_Dump totals per combo and month, tolerance EUR 0.01.
6. Threshold flag: |movement| > threshold.
7. FX translation: Σ prior TCY balance × (current rate − prior rate), for non-EUR rows.
8. Comment: client EUR movements, largest first; at most 10 names or until 90% is explained; journal labels from current-month Manual JE rows; "other clients" is the balancing figure after rounding.
9. Write the sheet into a copy: values for the summary columns, FX and comment; Excel formulas for the ledger totals, reconciliation, threshold and Y/N. Dark header, amounts shown as m/k, colour-coded Match/Unmatched and Y.

## Changes vs the original plan
- **[04/12/2026]** Two scripts merged into one, and the "GL playbook" reference dropped. With the one-line format, no free-text writing step is needed.
- **[04/12/2026]** The combo count in the Nov-26 file is **294**, not 296; the earlier count included a blank row and a footnote row.

## Changelog
- **[04/12/2026]** Plan agreed and built.
