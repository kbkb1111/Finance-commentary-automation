# Tasks – GL Monthly Commentary

## Done
- [x] **[04/12/2026]** Read and understand the GL combo extract
- [x] **[04/12/2026]** Agree comment style with the user (one line, up to 10 clients / 90%, FX in a separate column)
- [x] **[04/12/2026]** Docs: README, PRD, implementation plan, task list
- [x] **[04/12/2026]** Script `gl_commentary.py`: reconciliation, threshold, FX, commentary, review sheet
- [x] **[04/12/2026]** SKILL.md + commentary_rules.md
- [x] **[04/12/2026]** Tested on the Nov-26 file: 294 combos all Match, 99 above 500k, 99 comments, all comments add up to their movement, original file unchanged
- [x] **[04/12/2026]** Tested on modified copies:
  - Dec-26 vs Nov-26 labels, 20 fewer combos, 250k threshold → 274 combos, 103 Y (checked independently), negative movements between −250k and −500k flagged Y
  - Threshold row deleted → stops and asks; rerun with the user's threshold works
  - Unknown currency (JPY) → stops and asks; rerun with the given rate works
  - One summary value changed → shown as Unmatched, comment "Check reconciliation – unmatched"
- [x] **[04/12/2026]** Fixed: duplicate client names get their client ID; "EIR" keeps its capitals; "LLP" removed from names
- [x] **[04/12/2026]** Ran the skill again on GL_Combo_Extract_Nov2026_full.xlsx; regenerated output (same results: 294 Match, 99 Y, 99 comments)
- [x] **[04/12/2026]** Reran after the input file was updated (threshold in Parameters now 250k): 294 Match, 121 Y, 121 comments
- [x] **[04/12/2026]** User reviewed the output: approved, no wording changes needed
- [x] **[04/12/2026]** Removed personal names, paths and emails from the docs and skill files (README, PRD, implementation plan, task list, SKILL.md, commentary rules, script). Excel file properties are left as they are.

- [x] **[04/12/2026]** Published the skill, docs and sample input/output to GitHub (Finance-commentary-automation)

## To do
- [ ] Run on the next real monthly file (Dec-26)
- [ ] When the skill or docs change, copy them to the GitHub repo folder and push
