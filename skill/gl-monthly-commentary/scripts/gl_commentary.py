#!/usr/bin/env python3
"""
GL Monthly Commentary
=====================
Builds the "Checks and Commentary Review" sheet for a monthly GL combo extract
(a workbook with Combo_Summary, Ledger_Dump and Parameters sheets).

Steps:
  1. Read Combo_Summary, Ledger_Dump and Parameters.
  2. Detect the prior and current month from the Ledger_Dump Period column.
  3. Find the materiality threshold and FX rates in Parameters (no fixed cell addresses).
  4. Reconcile Combo_Summary to the Ledger_Dump totals per combo (Match / Unmatched).
  5. Flag combos whose movement is above +threshold or below -threshold (Y / N).
  6. Calculate FX translation per combo (prior TCY balance x change in rate).
  7. Write a one-line client commentary for every flagged combo.
  8. Save everything to a COPY of the workbook (<name>_commentary.xlsx).

The input file is never changed.

Exit codes (used by SKILL.md):
  0  success
  2  threshold not found        -> ask the user, rerun with --threshold <EUR amount>
  3  FX rate missing            -> ask the user, rerun with --fx CCY=<prior rate>:<current rate>
  4  layout problem (missing sheet/column, not exactly two months, ...)
  5  output could not be saved  (usually: the output file is open in Excel)
"""

import argparse
import re
import sys
import warnings
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter, quote_sheetname
from openpyxl.utils.cell import coordinate_from_string

warnings.filterwarnings("ignore")

REVIEW_SHEET = "Checks and Commentary Review"
RECON_TOLERANCE = 0.01          # EUR difference allowed for rounding
DEFAULT_MAX_NAMES = 10          # most client names in one comment
DEFAULT_COVERAGE = 0.90         # stop naming clients once 90% of the movement is explained
# Shows 1,234,567 as 1.2m and 260,000 as 260k (the cell keeps the full number)
AMOUNT_FORMAT = '[>=1000000]#,##0.0,,"m";[<=-1000000]-#,##0.0,,"m";#,##0,"k"'
LEGAL_SUFFIXES = {
    "gmbh", "sarl", "nv", "oy", "oyj", "bv", "sa", "sas", "spa", "srl", "plc", "ltd",
    "limited", "inc", "corp", "ag", "ab", "as", "asa", "aps", "llc", "llp", "lp", "kg", "se",
    "pte", "pty", "sl", "bvba", "kft", "sro", "spolka",
}

# Ledger_Dump columns the skill needs: key -> (header text, match type)
LEDGER_COLUMNS = {
    "period": ("period", "exact"),
    "source": ("source", "exact"),
    "combo": ("combo key", "exact"),
    "client_id": ("client id", "exact"),
    "client_name": ("client name", "exact"),
    "ccy": ("transaction ccy", "exact"),
    "tcy": ("amount (tcy)", "startswith"),
    "eur": ("amount (eur)", "startswith"),
    "reason": ("transaction type", "startswith"),
}


class StopRun(Exception):
    """Stops the run with an exit code and a plain-English message."""

    def __init__(self, code, message):
        super().__init__(message)
        self.code = code
        self.message = message


# ----------------------------------------------------------------------------
# Small helpers
# ----------------------------------------------------------------------------
def norm(value):
    return re.sub(r"\s+", " ", str(value)).strip().lower()


def find_sheet(sheet_names, wanted):
    for name in sheet_names:
        if norm(name) == norm(wanted):
            return name
    raise StopRun(4, f"Sheet '{wanted}' not found. Sheets in the file: {', '.join(sheet_names)}")


def find_column(columns, label, how, where):
    for col in columns:
        n = norm(col)
        if (how == "exact" and n == label) or (how == "startswith" and n.startswith(label)):
            return col
    raise StopRun(4, f"Column '{label}' not found in sheet {where}.")


def period_label(value):
    if isinstance(value, (datetime, pd.Timestamp)):
        return pd.Timestamp(value).strftime("%b-%y")
    return str(value).strip()


def period_date(label):
    try:
        return datetime.strptime(label, "%b-%y")
    except ValueError:
        raise StopRun(4, f"Cannot read the period '{label}' (expected something like 'Nov-26').")


def parse_date(value):
    if isinstance(value, (datetime, pd.Timestamp)):
        return pd.Timestamp(value)
    if not isinstance(value, str):
        return None
    try:
        return pd.to_datetime(value, dayfirst=True)
    except (ValueError, TypeError):
        return None


def is_number(value):
    return isinstance(value, (int, float)) and not isinstance(value, bool) and value == value


def short_name(name, client_id):
    """'Halvorsen Shipping AS' -> 'Halvorsen Shipping'; 'Portfolio level – no client' -> 'Portfolio level'."""
    if not isinstance(name, str) or not name.strip():
        return str(client_id)
    text = name.split(" – ")[0].strip()
    parts = text.split()
    if len(parts) > 1 and parts[-1].strip(".,").lower() in LEGAL_SUFFIXES:
        parts = parts[:-1]
    return " ".join(parts)


def reason_text(reason):
    """'Risk code reclass' -> 'risk code reclass'; keeps acronyms such as 'EIR deferral'."""
    text = str(reason).strip()
    if len(text) > 1 and text[0].isupper() and not text[1].isupper():
        text = text[0].lower() + text[1:]
    return text


# ----------------------------------------------------------------------------
# Parameters sheet: threshold and FX rates
# ----------------------------------------------------------------------------
def read_sheet_rows(path, sheet):
    wb = load_workbook(path, read_only=True, data_only=True)
    rows = [list(r) for r in wb[sheet].iter_rows(min_row=1, min_col=1, values_only=True)]
    wb.close()
    return rows


def find_threshold(rows):
    """Returns (value, cell address) or None. Looks for 'absolute movement' first, then 'threshold'."""
    best = None
    for r_i, row in enumerate(rows):
        texts = [norm(v) for v in row if isinstance(v, str)]
        if any("absolute movement" in t for t in texts):
            priority = 0
        elif any("threshold" in t for t in texts):
            priority = 1
        else:
            continue
        for c_i, value in enumerate(row):
            if is_number(value) and value > 0:
                if best is None or priority < best[0]:
                    best = (priority, float(value), f"{get_column_letter(c_i + 1)}{r_i + 1}")
                break
    return None if best is None else (best[1], best[2])


def find_fx_rates(rows, prior, current):
    """Reads the FX table under the 'Currency' header. Returns {CCY: {period: rate}}."""
    header_row = header_col = None
    for r_i, row in enumerate(rows):
        for c_i, value in enumerate(row):
            if isinstance(value, str) and norm(value) == "currency":
                header_row, header_col = r_i, c_i
                break
        if header_row is not None:
            break
    if header_row is None:
        return {}

    period_cols = {}
    for c_i, value in enumerate(rows[header_row]):
        if c_i <= header_col:
            continue
        d = parse_date(value)
        if d is None:
            continue
        for p in (prior, current):
            pd_ = period_date(p)
            if d.year == pd_.year and d.month == pd_.month:
                period_cols[p] = c_i

    rates = {}
    for row in rows[header_row + 1:]:
        if header_col >= len(row):
            break
        ccy = row[header_col]
        if not isinstance(ccy, str) or not re.fullmatch(r"[A-Za-z]{3}", ccy.strip()):
            break
        rates[ccy.strip().upper()] = {
            p: float(row[c]) for p, c in period_cols.items() if c < len(row) and is_number(row[c])
        }
    return rates


def parse_fx_overrides(items):
    """--fx USD=0.92:0.945  ->  {'USD': (0.92, 0.945)}"""
    result = {}
    for item in items or []:
        m = re.fullmatch(r"\s*([A-Za-z]{3})\s*=\s*([0-9.]+)\s*:\s*([0-9.]+)\s*", item)
        if not m:
            raise StopRun(4, f"Could not read --fx '{item}'. Use the form USD=0.92:0.945")
        result[m.group(1).upper()] = (float(m.group(2)), float(m.group(3)))
    return result


# ----------------------------------------------------------------------------
# Commentary
# ----------------------------------------------------------------------------
def build_comment(total, clients, max_names, coverage):
    """
    clients: list of dicts with name, mv, je_amt, je_reasons (sorted by size of mv, largest first).
    Returns the one-line comment. 'Other clients' is the balancing figure after rounding,
    so the amounts shown always add up to the rounded movement.
    """
    unit, scale, dec = ("m", 1e6, 1) if abs(total) >= 1e6 else ("k", 1e3, 0)

    def rnd(v):
        return round(v / scale, dec) + 0.0  # + 0.0 turns -0.0 into 0.0

    def fmt(v):
        return f"{v:+,.{dec}f}{unit}"

    named, explained = [], 0.0
    for c in clients:
        if len(named) >= max_names:
            break
        if abs(total - explained) <= (1 - coverage) * abs(total):
            break
        if rnd(c["mv"]) == 0:
            continue
        named.append(c)
        explained += c["mv"]

    name_count = {}
    for c in named:
        name_count[c["name"]] = name_count.get(c["name"], 0) + 1

    parts = []
    for c in named:
        label = c["name"] if name_count[c["name"]] == 1 else f"{c['name']} ({c['client_id']})"
        text = f"{label} {fmt(rnd(c['mv']))}"
        if c["je_amt"] and c["je_reasons"]:
            reasons = " / ".join(c["je_reasons"])
            word = "journal" if len(c["je_reasons"]) == 1 else "journals"
            prefix = "due to" if abs(c["je_amt"]) >= 0.5 * abs(c["mv"]) else "partly due to"
            text += f" {prefix} {reasons} {word}"
        parts.append(text)

    others = round(rnd(total) - sum(rnd(c["mv"]) for c in named), dec) + 0.0
    if others != 0:
        parts.append(f"other clients {fmt(others)}")
    return ", ".join(parts) if parts else "No client-level movement found"


# ----------------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------------
def run(args):
    in_path = Path(args.input).resolve()
    if not in_path.exists():
        raise StopRun(4, f"File not found: {in_path}")
    out_path = Path(args.out).resolve() if args.out else in_path.with_name(f"{in_path.stem}_commentary.xlsx")
    if out_path == in_path:
        raise StopRun(4, "The output file cannot be the same as the input file (the original is never changed).")

    # ---- 1. Read sheets -----------------------------------------------------
    xl = pd.ExcelFile(in_path)
    s_sheet = find_sheet(xl.sheet_names, "Combo_Summary")
    l_sheet = find_sheet(xl.sheet_names, "Ledger_Dump")
    p_sheet = find_sheet(xl.sheet_names, "Parameters")
    summary_raw = xl.parse(s_sheet)
    ledger_raw = xl.parse(l_sheet)
    xl.close()

    lcols = {k: find_column(ledger_raw.columns, lbl, how, l_sheet) for k, (lbl, how) in LEDGER_COLUMNS.items()}
    L = ledger_raw[list(lcols.values())].rename(columns={v: k for k, v in lcols.items()})
    L = L[L["combo"].notna()].copy()
    L["period"] = L["period"].map(period_label)
    L["ccy"] = L["ccy"].fillna("EUR").astype(str).str.strip().str.upper()
    L["eur"] = pd.to_numeric(L["eur"], errors="coerce").fillna(0.0)
    L["tcy"] = pd.to_numeric(L["tcy"], errors="coerce").fillna(0.0)
    L["source"] = L["source"].fillna("").astype(str)

    # ---- 2. Months ----------------------------------------------------------
    periods = sorted(L["period"].dropna().unique(), key=period_date)
    if len(periods) != 2:
        raise StopRun(4, f"Expected exactly 2 months in Ledger_Dump, found {len(periods)}: {', '.join(periods)}")
    prior, current = periods

    # ---- Combo_Summary columns ----------------------------------------------
    scols = [c for c in summary_raw.columns if not str(c).startswith("Unnamed")]
    combo_col = find_column(scols, "combo key", "exact", s_sheet)
    prior_col = find_column(scols, norm(prior), "startswith", s_sheet)
    cur_col = find_column(scols, norm(current), "startswith", s_sheet)
    mov_col = find_column(scols, "movement", "startswith", s_sheet)
    S = summary_raw[scols].copy()
    for c in (prior_col, cur_col, mov_col):
        S[c] = pd.to_numeric(S[c], errors="coerce")
    S = S[S[combo_col].notna() & S[prior_col].notna() & S[cur_col].notna()].reset_index(drop=True)
    if S.empty:
        raise StopRun(4, f"No combo rows found in {s_sheet}.")

    # ---- 3. Threshold and FX ------------------------------------------------
    p_rows = read_sheet_rows(in_path, p_sheet)
    if args.threshold is not None:
        threshold, threshold_cell, threshold_source = float(args.threshold), None, "given by user"
    else:
        found = find_threshold(p_rows)
        if found is None:
            raise StopRun(2, "No materiality threshold found in the Parameters sheet. "
                             "Ask the user for the threshold (EUR) and rerun with --threshold <amount>.")
        threshold, threshold_cell = found
        threshold_source = f"Parameters!{threshold_cell}"

    rates = find_fx_rates(p_rows, prior, current)
    for ccy, (r_prior, r_cur) in parse_fx_overrides(args.fx).items():
        rates[ccy] = {prior: r_prior, current: r_cur}
    rates.setdefault("EUR", {prior: 1.0, current: 1.0})
    missing = sorted(c for c in L["ccy"].unique()
                     if c != "EUR" and not (prior in rates.get(c, {}) and current in rates.get(c, {})))
    if missing:
        raise StopRun(3, f"FX rates missing for: {', '.join(missing)} ({prior} and/or {current}). "
                         f"Ask the user and rerun with --fx CCY=<{prior} rate>:<{current} rate> (EUR per 1 unit).")

    # ---- 4. Reconciliation --------------------------------------------------
    led_tot = L.groupby(["combo", "period"])["eur"].sum().unstack(fill_value=0.0)
    for p in periods:
        if p not in led_tot.columns:
            led_tot[p] = 0.0
    S["_led_prior"] = S[combo_col].map(led_tot[prior]).fillna(0.0)
    S["_led_cur"] = S[combo_col].map(led_tot[current]).fillna(0.0)
    S["_match"] = ((S[prior_col] - S["_led_prior"]).abs() < RECON_TOLERANCE) & \
                  ((S[cur_col] - S["_led_cur"]).abs() < RECON_TOLERANCE)

    # ---- 5. Threshold flag (both directions) --------------------------------
    S["_above"] = S[mov_col].abs() > threshold

    # ---- 6. FX translation per combo ----------------------------------------
    fx_rows = L[(L["period"] == prior) & (L["ccy"] != "EUR")]
    fx = fx_rows.groupby(["combo", "ccy"])["tcy"].sum().reset_index()
    fx["fx"] = [t * (rates[c][current] - rates[c][prior]) for t, c in zip(fx["tcy"], fx["ccy"])]
    S["_fx"] = S[combo_col].map(fx.groupby("combo")["fx"].sum()).fillna(0.0)

    # ---- 7. Client movements and commentary ---------------------------------
    cm = L.groupby(["combo", "client_id", "period"])["eur"].sum().unstack(fill_value=0.0)
    for p in periods:
        if p not in cm.columns:
            cm[p] = 0.0
    cm["mv"] = cm[current] - cm[prior]
    names = L.groupby("client_id")["client_name"].first()
    je = L[(L["period"] == current) & L["source"].str.lower().str.contains("manual")]
    je_amt = je.groupby(["combo", "client_id"])["eur"].sum()
    je_reasons = je.groupby(["combo", "client_id"])["reason"].agg(
        lambda s: list(dict.fromkeys(reason_text(x) for x in s if pd.notna(x) and str(x).strip())))
    cm_by_combo = {k: g.droplevel(0) for k, g in cm.groupby(level=0)}

    comments = []
    for _, row in S.iterrows():
        if not row["_above"]:
            comments.append(None)
            continue
        if not row["_match"]:
            comments.append("Check reconciliation – unmatched")
            continue
        combo = row[combo_col]
        g = cm_by_combo.get(combo)
        clients = []
        if g is not None:
            g = g.reindex(g["mv"].abs().sort_values(ascending=False).index)
            for cid, r in g.iterrows():
                clients.append({
                    "name": short_name(names.get(cid), cid),
                    "client_id": str(cid),
                    "mv": float(r["mv"]),
                    "je_amt": float(je_amt.get((combo, cid), 0.0)),
                    "je_reasons": je_reasons.get((combo, cid), []),
                })
        comments.append(build_comment(float(row[mov_col]), clients, args.max_names, args.coverage))
    S["_comment"] = comments

    # ---- 8. Write the review sheet to a copy --------------------------------
    write_review(in_path, out_path, S, scols, combo_col, prior_col, cur_col, mov_col,
                 lcols, list(ledger_raw.columns), l_sheet, p_sheet, prior, current,
                 threshold, threshold_cell)

    # ---- Summary for the user -----------------------------------------------
    unmatched = S.loc[~S["_match"], combo_col].tolist()
    print("RUN SUMMARY")
    print(f"  Input file        : {in_path}")
    print(f"  Output file       : {out_path}")
    print(f"  Months            : {prior} (prior) vs {current} (current)")
    print(f"  Combos            : {len(S)}")
    print(f"  Reconciliation    : {int(S['_match'].sum())} Match, {len(unmatched)} Unmatched")
    for c in unmatched:
        print(f"      Unmatched     : {c}")
    print(f"  Threshold (EUR)   : {threshold:,.0f}  (source: {threshold_source})")
    print(f"  Above threshold   : {int(S['_above'].sum())} combos (Y), {int((~S['_above']).sum())} below (N)")
    print(f"  Comments written  : {int(S['_comment'].notna().sum())}")
    print(f"  FX currencies     : {', '.join(sorted(c for c in rates if c in set(L['ccy'])))}")


def write_review(in_path, out_path, S, scols, combo_col, prior_col, cur_col, mov_col,
                 lcols, ledger_columns, l_sheet, p_sheet, prior, current, threshold, threshold_cell):
    wb = load_workbook(in_path)  # keeps the original formulas
    if REVIEW_SHEET in wb.sheetnames:
        del wb[REVIEW_SHEET]
    for ws_ in wb.worksheets:
        ws_.sheet_view.tabSelected = False
    ws = wb.create_sheet(REVIEW_SHEET, 0)
    ws.sheet_view.tabSelected = True
    wb.active = 0

    n = len(scols)
    letter = {c: get_column_letter(i + 1) for i, c in enumerate(scols)}
    extra = [f"Ledger total {prior} (EUR)", f"Ledger total {current} (EUR)", "Reconciliation status",
             "Threshold (EUR)", "Above threshold (Y/N)", "FX translation (EUR)", "Commentary"]
    headers = list(scols) + extra
    col_lp, col_lc, col_rec, col_thr, col_abv, col_fx, col_com = [get_column_letter(n + i + 1) for i in range(7)]

    def lcol(key):
        return get_column_letter(ledger_columns.index(lcols[key]) + 1)

    lq = quote_sheetname(l_sheet)
    eur_rng = f"{lq}!${lcol('eur')}:${lcol('eur')}"
    combo_rng = f"{lq}!${lcol('combo')}:${lcol('combo')}"
    period_rng = f"{lq}!${lcol('period')}:${lcol('period')}"
    if threshold_cell:
        tc, tr = coordinate_from_string(threshold_cell)
        threshold_ref = f"={quote_sheetname(p_sheet)}!${tc}${tr}"
    else:
        threshold_ref = threshold

    ws.append(headers)
    k, pc, cc, mc = letter[combo_col], letter[prior_col], letter[cur_col], letter[mov_col]
    for i, row in S.iterrows():
        r = i + 2
        values = []
        for c in scols:
            v = row[c]
            if isinstance(v, float) and v != v:
                v = None
            elif isinstance(v, float) and c not in (prior_col, cur_col, mov_col) and v.is_integer():
                v = int(v)
            values.append(v)
        values += [
            f'=SUMIFS({eur_rng},{combo_rng},${k}{r},{period_rng},"{prior}")',
            f'=SUMIFS({eur_rng},{combo_rng},${k}{r},{period_rng},"{current}")',
            f'=IF(AND(ABS({pc}{r}-{col_lp}{r})<{RECON_TOLERANCE},ABS({cc}{r}-{col_lc}{r})<{RECON_TOLERANCE}),'
            f'"Match","Unmatched")',
            threshold_ref,
            f'=IF(ABS({mc}{r})>{col_thr}{r},"Y","N")',
            float(row["_fx"]),
            row["_comment"],
        ]
        ws.append(values)

    last = len(S) + 1
    # Header style
    header_fill = PatternFill("solid", fgColor="1F2937")
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[1].height = 32
    # Number formats and widths
    for col in (pc, cc, mc, col_lp, col_lc, col_thr, col_fx):
        for r in range(2, last + 1):
            ws[f"{col}{r}"].number_format = AMOUNT_FORMAT
    widths = {c: 14 for c in headers}
    for c in scols:
        if "description" in norm(c):
            widths[c] = 34
    widths[combo_col] = 22
    widths["Commentary"] = 110
    for i, h in enumerate(headers, start=1):
        ws.column_dimensions[get_column_letter(i)].width = widths.get(h, 14)
    for r in range(2, last + 1):
        ws[f"{col_com}{r}"].alignment = Alignment(wrap_text=True, vertical="top")
    # Colour coding
    green, green_font = PatternFill("solid", fgColor="C6EFCE"), Font(color="006100")
    red, red_font = PatternFill("solid", fgColor="FFC7CE"), Font(color="9C0006")
    amber, amber_font = PatternFill("solid", fgColor="FFEB9C"), Font(color="9C5700")
    ws.conditional_formatting.add(f"{col_rec}2:{col_rec}{last}",
                                  CellIsRule(operator="equal", formula=['"Match"'], fill=green, font=green_font))
    ws.conditional_formatting.add(f"{col_rec}2:{col_rec}{last}",
                                  CellIsRule(operator="equal", formula=['"Unmatched"'], fill=red, font=red_font))
    ws.conditional_formatting.add(f"{col_abv}2:{col_abv}{last}",
                                  CellIsRule(operator="equal", formula=['"Y"'], fill=amber, font=amber_font))
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = f"A1:{col_com}{last}"
    wb.calculation.fullCalcOnLoad = True

    try:
        wb.save(out_path)
    except PermissionError:
        raise StopRun(5, f"Could not save {out_path}. It is probably open in Excel - close it and run again.")


def main():
    ap = argparse.ArgumentParser(description="Build the 'Checks and Commentary Review' sheet for a GL combo extract.")
    ap.add_argument("input", help="Path to the monthly GL combo extract (.xlsx)")
    ap.add_argument("--out", help="Output path (default: <input name>_commentary.xlsx next to the input)")
    ap.add_argument("--threshold", type=float, help="Materiality threshold in EUR (only if not in Parameters)")
    ap.add_argument("--fx", action="append", help="Missing FX rate, e.g. --fx JPY=0.0061:0.0062 (prior:current)")
    ap.add_argument("--max-names", type=int, default=DEFAULT_MAX_NAMES)
    ap.add_argument("--coverage", type=float, default=DEFAULT_COVERAGE)
    args = ap.parse_args()
    try:
        run(args)
    except StopRun as e:
        print(f"STOPPED: {e.message}")
        sys.exit(e.code)


if __name__ == "__main__":
    main()
