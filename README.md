# Finance Commentary Automation – GL Monthly Commentary

A Claude Code **skill** that turns the monthly GL combo extract into a reviewed, commented workbook.

## What it does
You give it the monthly extract (for example, `GL_Combo_Extract_Nov2026_full.xlsx`). It saves a **copy** of the file (`..._commentary.xlsx`) with a new first sheet called **Checks and Commentary Review**. For each combo (GL account | product code | risk code), that sheet shows:

- **Reconciliation:** do the Combo_Summary balances match the Ledger_Dump totals for both months? → Match / Unmatched
- **Threshold check:** is the EUR movement above +threshold or below −threshold (threshold taken from the Parameters sheet)? → Y / N
- **FX translation:** how much of the movement comes from exchange-rate changes
- **Commentary:** a one-line list of the clients behind the movement, for example
  `Stellar Pharma -30.0m, BerkenPlastics -14.3m due to risk code reclass journal, ..., other clients -7.9m`

The original file is never changed.

## How to use it
In Claude Code, ask something like:
> "Run the GL monthly commentary on GL_Combo_Extract_Dec2026_full.xlsx"

If the file has no threshold or is missing an FX rate, Claude asks you for it.

## Repository layout
| What | Where |
|---|---|
| The Claude Code skill (instructions + script) | `skill/gl-monthly-commentary/` |
| Main script | `skill/gl-monthly-commentary/scripts/gl_commentary.py` |
| Comment rules | `skill/gl-monthly-commentary/references/commentary_rules.md` |
| Project docs (PRD, implementation plan, task list) | `docs/` |
| Sample input (Nov-26 extract) | `samples/GL_Combo_Extract_Nov2026_full.xlsx` |
| Sample output | `samples/output/GL_Combo_Extract_Nov2026_full_commentary.xlsx` |

## Install the skill
Copy the `skill/gl-monthly-commentary` folder into your Claude Code skills folder:
- Windows: `%USERPROFILE%\.claude\skills\`
- macOS / Linux: `~/.claude/skills/`

You can also run the script directly, without Claude Code:
```
python skill/gl-monthly-commentary/scripts/gl_commentary.py samples/GL_Combo_Extract_Nov2026_full.xlsx --out my_output.xlsx
```

## Requirements
- Python 3 with `pandas` and `openpyxl` (`pip install pandas openpyxl`).
- Free: everything runs locally, with no paid services.

## Changelog
- **[04/12/2026]** First version: reconciliation, two-way threshold check, FX translation and one-line client commentary in the new "Checks and Commentary Review" sheet. Tested on the Nov-26 file and on 4 modified test copies.
- **[04/12/2026]** Ran on the updated Nov-26 file (threshold in Parameters changed to 250k): 294 Match, 121 combos above threshold, 121 comments. Output reviewed and approved.
- **[04/12/2026]** Privacy: personal names and paths removed from the docs and skill files.
- **[04/12/2026]** Published to GitHub: skill, docs and sample files.
