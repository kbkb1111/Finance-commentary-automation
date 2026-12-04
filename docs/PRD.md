# PRD – GL Monthly Commentary skill

## Problem
Each month, financial controllers have to explain every material movement in the GL combo extract by hand. This is slow, and the amounts in hand-written comments don't always add up.

## Users
Financial controllers. They want client names and amounts, not prose.

## Input
The monthly GL combo extract (.xlsx) with these sheets:
- **Combo_Summary:** one row per combo with prior and current EUR balances and the movement
- **Ledger_Dump:** client-level rows for both months (TCY and EUR, with source = closing balance / system / manual JE)
- **Parameters:** FX rates (EUR per unit) at both month-ends, and the materiality threshold

## Requirements
| # | Requirement | Status |
|---|---|---|
| R1 | Output is a new sheet "Checks and Commentary Review" in a copy of the workbook; the original is never changed | Done |
| R2 | Sheet starts with all Combo_Summary columns | Done |
| R3 | Reconciliation: prior and current balances vs the Ledger_Dump totals → Match / Unmatched | Done |
| R4 | Threshold read from Parameters; applies both ways (above +T or below −T) → Y / N | Done |
| R5 | If no threshold is found, ask the user | Done |
| R6 | FX translation for the whole combo in its own column | Done |
| R7 | One-line comment: up to 10 clients (increases and decreases), until 90% of the movement is explained; remainder = "other clients" | Done |
| R8 | Client amounts are plain EUR movements (FX included) | Done |
| R9 | A client whose movement comes from a manual journal gets "due to <reason> journal" | Done |
| R10 | Works every month: no hard-coded months, combo counts, threshold or currencies | Done |
| R11 | If an FX rate is missing, ask the user | Done |
| R12 | No personal names or emails in the project docs or skill files | Done |

## Out of scope (for now)
- Control or red-flag sections
- Splitting a client's movement into repayment, drawdown and similar
- Manual journal total columns (added, then removed on 04/12/2026)

## Changelog
- **[04/12/2026]** PRD created. Decisions: controllers are the audience; Excel output; one-line comments; up to 10 names / 90% coverage; FX in a separate column; manual journal columns removed; new sheet named "Checks and Commentary Review"; ask the user when the threshold or an FX rate is missing.
- **[04/12/2026]** Output approved after the run at the 250k threshold (121 comments). Added R12: no personal details in the docs or skill files.
