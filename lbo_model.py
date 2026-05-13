"""
Leveraged Buyout (LBO) Model — Asia Consumer Sector
=====================================================
Fully integrated LBO model for a hypothetical acquisition of a mid-market
Asian consumer goods company. Models 60/40 debt-to-equity capital structure
across senior secured, mezzanine, and PIK tranches. Three-statement model
with dynamic debt schedule, covenant compliance, and IRR/MOIC sensitivity.

Author : Atharva Bhardwaj
Date   : Jan 2025 – Feb 2025
"""

import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
from openpyxl.utils import get_column_letter

# ========================== STYLING ========================================

NAVY       = "1B2A4A"
DARK_BLUE  = "2C3E6B"
GOLD       = "C9A54E"
WHITE      = "FFFFFF"
LIGHT_GREY = "F2F2F2"
MED_GREY   = "D9D9D9"
RED_BG     = "FDE8E8"
GREEN_BG   = "E8F5E9"
YELLOW_BG  = "FFFF00"

hdr_font    = Font(name="Arial", bold=True, color=WHITE, size=10)
hdr_fill    = PatternFill("solid", fgColor=NAVY)
sub_hdr_fill= PatternFill("solid", fgColor=DARK_BLUE)
gold_fill   = PatternFill("solid", fgColor=GOLD)
input_font  = Font(name="Arial", color="0000FF", size=10)       # Blue = hardcoded inputs
calc_font   = Font(name="Arial", color="000000", size=10)       # Black = formulas
link_font   = Font(name="Arial", color="008000", size=10)       # Green = cross-sheet links
bold_font   = Font(name="Arial", bold=True, size=10)
normal_font = Font(name="Arial", size=10)
pct_fmt     = '0.0%'
mult_fmt    = '0.0"x"'
curr_fmt    = '#,##0'
curr_fmt1   = '#,##0.0'
neg_curr    = '#,##0;(#,##0);"-"'
thin_border = Border(
    left=Side("thin", color=MED_GREY), right=Side("thin", color=MED_GREY),
    top=Side("thin", color=MED_GREY), bottom=Side("thin", color=MED_GREY),
)

def _sc(ws, row, col, val, font=None, fmt=None, fill=None):
    """Set cell with optional formatting."""
    cell = ws.cell(row=row, column=col, value=val)
    cell.font = font or normal_font
    cell.border = thin_border
    cell.alignment = Alignment(horizontal="center")
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    return cell

def _header_row(ws, row, values):
    for ci, v in enumerate(values, 1):
        cell = ws.cell(row=row, column=ci, value=v)
        cell.font = hdr_font
        cell.fill = hdr_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border

def _sub_header(ws, row, col, val, span=1):
    cell = ws.cell(row=row, column=col, value=val)
    cell.font = Font(name="Arial", bold=True, color=WHITE, size=10)
    cell.fill = sub_hdr_fill
    cell.border = thin_border
    if span > 1:
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col+span-1)

def auto_width(ws, min_w=14):
    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        ws.column_dimensions[letter].width = min_w


# ========================== DEAL ASSUMPTIONS ===============================

# All values in ₹ crore unless noted
DEAL = {
    "target_name":    "AsiaConsumer Holdings Ltd.",
    "currency":       "INR Crore",
    "ebitda_entry":   800,           # LTM EBITDA
    "entry_multiple": 8.0,           # EV / EBITDA entry
    "debt_pct":       0.60,          # 60% debt / 40% equity

    # Debt tranches (% of total debt)
    "senior_pct":     0.55,          # Senior secured
    "mezz_pct":       0.30,          # Mezzanine
    "pik_pct":        0.15,          # PIK toggle

    # Interest rates
    "senior_rate":    0.085,         # 8.5%
    "mezz_rate":      0.120,         # 12.0%
    "pik_rate":       0.140,         # 14.0% (PIK — compounds)

    # Amortisation
    "senior_amort":   0.05,          # 5% annual mandatory amort of senior
    "cash_sweep_pct": 0.50,          # 50% of excess FCF

    # Covenants
    "min_dscr":       1.20,          # Minimum debt service coverage ratio
    "max_leverage":   5.0,           # Maximum Total Debt / EBITDA

    # Operating assumptions
    "revenue_base":   4500,          # Base year revenue
    "rev_growth":     0.08,          # Annual revenue growth
    "ebitda_margin":  0.178,         # EBITDA margin (gives ~800 on 4500)
    "tax_rate":       0.25,
    "capex_pct":      0.04,          # % of revenue
    "dna_pct":        0.025,         # D&A % of revenue
    "nwc_pct_rev":    0.12,          # NWC as % of revenue

    # Exit assumptions
    "hold_periods":   [3, 5, 7],
    "entry_multiples":[7.0, 8.0, 9.0],
    "exit_multiples": [8.0, 9.0, 10.0, 11.0],
    "projection_yrs": 7,
}


# ========================== MODEL BUILDER ==================================

def build_lbo_model(output_path: str):
    wb = Workbook()
    D = DEAL
    yrs = D["projection_yrs"]

    ev_entry     = D["ebitda_entry"] * D["entry_multiple"]
    total_debt   = ev_entry * D["debt_pct"]
    equity       = ev_entry * (1 - D["debt_pct"])
    senior_debt  = total_debt * D["senior_pct"]
    mezz_debt    = total_debt * D["mezz_pct"]
    pik_debt     = total_debt * D["pik_pct"]

    # ===== Sheet 1: Deal Summary =====
    ws1 = wb.active
    ws1.title = "Deal Summary"
    ws1.sheet_properties.tabColor = NAVY

    labels_vals = [
        ("DEAL SUMMARY", None, True),
        ("Target Company", D["target_name"]),
        ("Currency", D["currency"]),
        ("", None),
        ("VALUATION", None, True),
        ("LTM EBITDA", D["ebitda_entry"], curr_fmt),
        ("Entry Multiple (EV/EBITDA)", D["entry_multiple"], mult_fmt),
        ("Enterprise Value", ev_entry, curr_fmt),
        ("", None),
        ("CAPITAL STRUCTURE", None, True),
        ("Total Debt (60%)", total_debt, curr_fmt),
        ("  Senior Secured (55% of debt)", senior_debt, curr_fmt),
        ("  Mezzanine (30% of debt)", mezz_debt, curr_fmt),
        ("  PIK Toggle (15% of debt)", pik_debt, curr_fmt),
        ("Sponsor Equity (40%)", equity, curr_fmt),
        ("Total Sources", ev_entry, curr_fmt),
        ("", None),
        ("DEBT TERMS", None, True),
        ("Senior Rate", D["senior_rate"], pct_fmt),
        ("Mezzanine Rate", D["mezz_rate"], pct_fmt),
        ("PIK Rate", D["pik_rate"], pct_fmt),
        ("Senior Amortisation (annual)", D["senior_amort"], pct_fmt),
        ("Cash Sweep %", D["cash_sweep_pct"], pct_fmt),
        ("", None),
        ("COVENANTS", None, True),
        ("Min DSCR", D["min_dscr"], '0.00"x"'),
        ("Max Leverage (Debt/EBITDA)", D["max_leverage"], '0.0"x"'),
        ("", None),
        ("OPERATING ASSUMPTIONS", None, True),
        ("Base Revenue", D["revenue_base"], curr_fmt),
        ("Revenue Growth", D["rev_growth"], pct_fmt),
        ("EBITDA Margin", D["ebitda_margin"], pct_fmt),
        ("Tax Rate", D["tax_rate"], pct_fmt),
        ("Capex (% of Rev)", D["capex_pct"], pct_fmt),
        ("D&A (% of Rev)", D["dna_pct"], pct_fmt),
        ("NWC (% of Rev)", D["nwc_pct_rev"], pct_fmt),
    ]

    for i, item in enumerate(labels_vals, 1):
        label = item[0]
        val = item[1] if len(item) > 1 else None
        is_section = len(item) > 2 and item[2] is True if len(item) > 2 else False
        fmt = item[2] if len(item) > 2 and item[2] is not True else None

        ws1.cell(row=i, column=1, value=label)
        if is_section:
            ws1.cell(row=i, column=1).font = Font(name="Arial", bold=True, size=11, color=GOLD)
            ws1.cell(row=i, column=1).fill = PatternFill("solid", fgColor=NAVY)
            ws1.cell(row=i, column=2).fill = PatternFill("solid", fgColor=NAVY)
        else:
            ws1.cell(row=i, column=1).font = bold_font if val is not None else normal_font
        if val is not None:
            cell = ws1.cell(row=i, column=2, value=val)
            cell.font = input_font
            if fmt:
                cell.number_format = fmt
            cell.border = thin_border

    ws1.column_dimensions["A"].width = 35
    ws1.column_dimensions["B"].width = 20

    # ===== Compute model year-by-year =====
    # We'll store computed values for the formula-based Excel sheets
    model = {"years": list(range(yrs + 1))}  # 0 = entry year

    rev = [D["revenue_base"]]
    for y in range(1, yrs + 1):
        rev.append(rev[-1] * (1 + D["rev_growth"]))
    model["revenue"] = rev

    ebitda = [r * D["ebitda_margin"] for r in rev]
    model["ebitda"] = ebitda

    dna = [r * D["dna_pct"] for r in rev]
    ebit = [ebitda[i] - dna[i] for i in range(len(rev))]
    tax_exp = [max(ebit[i] * D["tax_rate"], 0) for i in range(len(rev))]
    net_income = [ebit[i] - tax_exp[i] for i in range(len(rev))]
    capex = [r * D["capex_pct"] for r in rev]
    nwc = [r * D["nwc_pct_rev"] for r in rev]
    delta_nwc = [0] + [nwc[i] - nwc[i-1] for i in range(1, len(rev))]

    model["dna"] = dna
    model["ebit"] = ebit
    model["tax"] = tax_exp
    model["net_income"] = net_income
    model["capex"] = capex
    model["nwc"] = nwc
    model["delta_nwc"] = delta_nwc

    # Levered FCF (before debt service)
    lfcf = [net_income[i] + dna[i] - capex[i] - delta_nwc[i] for i in range(len(rev))]
    model["lfcf"] = lfcf

    # Debt schedule
    sr_bal = [senior_debt]
    mz_bal = [mezz_debt]
    pk_bal = [pik_debt]
    sr_int, mz_int, pk_int = [0], [0], [0]
    sr_amort_sched = [0]
    sweep_sched = [0]
    total_ds = [0]
    dscr_arr = [0]
    leverage_arr = [total_debt / D["ebitda_entry"]]

    for y in range(1, yrs + 1):
        # Interest
        s_int = sr_bal[y-1] * D["senior_rate"]
        m_int = mz_bal[y-1] * D["mezz_rate"]
        p_int = pk_bal[y-1] * D["pik_rate"]  # PIK — adds to balance

        sr_int.append(s_int)
        mz_int.append(m_int)
        pk_int.append(p_int)

        # Mandatory amortisation (senior only)
        mand_amort = senior_debt * D["senior_amort"]
        mand_amort = min(mand_amort, sr_bal[y-1])

        # Cash available for debt service
        cash_for_ds = lfcf[y] - s_int - m_int  # PIK doesn't use cash

        # Cash sweep (applied to senior first, then mezz)
        excess_cash = max(cash_for_ds - mand_amort, 0)
        sweep = excess_cash * D["cash_sweep_pct"]

        # Apply to senior first
        sr_paydown = min(mand_amort + sweep, sr_bal[y-1])
        remaining_sweep = max(sweep - (sr_paydown - mand_amort), 0)

        # If senior fully repaid, apply remaining to mezz
        mz_paydown = min(remaining_sweep, mz_bal[y-1])

        new_sr = max(sr_bal[y-1] - sr_paydown, 0)
        new_mz = max(mz_bal[y-1] - mz_paydown, 0)
        new_pk = pk_bal[y-1] + p_int  # PIK compounds

        sr_bal.append(new_sr)
        mz_bal.append(new_mz)
        pk_bal.append(new_pk)

        sr_amort_sched.append(sr_paydown)
        sweep_sched.append(sweep)

        ds = s_int + m_int + sr_paydown
        total_ds.append(ds)

        dscr = lfcf[y] / max(ds, 1)
        dscr_arr.append(dscr)

        total_d = new_sr + new_mz + new_pk
        leverage_arr.append(total_d / max(ebitda[y], 1))

    model["sr_bal"] = sr_bal
    model["mz_bal"] = mz_bal
    model["pk_bal"] = pk_bal
    model["sr_int"] = sr_int
    model["mz_int"] = mz_int
    model["pk_int"] = pk_int
    model["sr_amort"] = sr_amort_sched
    model["sweep"] = sweep_sched
    model["total_ds"] = total_ds
    model["dscr"] = dscr_arr
    model["leverage"] = leverage_arr

    # ===== Sheet 2: Three-Statement Model =====
    ws2 = wb.create_sheet("Three-Statement Model")
    ws2.sheet_properties.tabColor = DARK_BLUE

    # Column layout: A=label, B=Year0, C=Year1 ... H=Year7
    yr_labels = ["Entry"] + [f"Year {y}" for y in range(1, yrs + 1)]
    headers = [""] + yr_labels
    _header_row(ws2, 1, headers)

    r = 2
    _sub_header(ws2, r, 1, "INCOME STATEMENT", len(headers))
    r += 1

    rows_is = [
        ("Revenue", model["revenue"], curr_fmt),
        ("EBITDA", model["ebitda"], curr_fmt),
        ("D&A", model["dna"], curr_fmt),
        ("EBIT", model["ebit"], curr_fmt),
        ("Interest — Senior", model["sr_int"], curr_fmt),
        ("Interest — Mezzanine", model["mz_int"], curr_fmt),
        ("Interest — PIK (non-cash)", model["pk_int"], curr_fmt),
        ("EBT", [ebit[i] - sr_int[i] - mz_int[i] for i in range(len(rev))], curr_fmt),
        ("Tax Expense", model["tax"], curr_fmt),
        ("Net Income", model["net_income"], curr_fmt),
    ]

    for label, vals, fmt in rows_is:
        _sc(ws2, r, 1, label, font=bold_font if label in ("Revenue","EBITDA","EBIT","Net Income") else normal_font)
        for ci, v in enumerate(vals, 2):
            _sc(ws2, r, ci, round(v, 1), font=calc_font, fmt=fmt)
        r += 1

    r += 1
    _sub_header(ws2, r, 1, "CASH FLOW STATEMENT", len(headers))
    r += 1

    rows_cf = [
        ("Net Income", model["net_income"], curr_fmt),
        ("(+) D&A", model["dna"], curr_fmt),
        ("(-) Capex", model["capex"], curr_fmt),
        ("(-) Δ NWC", model["delta_nwc"], curr_fmt),
        ("Levered FCF (pre-debt service)", model["lfcf"], curr_fmt),
        ("(-) Senior Interest", model["sr_int"], curr_fmt),
        ("(-) Mezz Interest", model["mz_int"], curr_fmt),
        ("(-) Senior Amortisation", model["sr_amort"], curr_fmt),
        ("(-) Cash Sweep", model["sweep"], curr_fmt),
        ("FCF After Debt Service", [lfcf[i] - sr_int[i] - mz_int[i] - sr_amort_sched[i] - sweep_sched[i] for i in range(len(rev))], curr_fmt),
    ]

    for label, vals, fmt in rows_cf:
        is_bold = "FCF" in label
        _sc(ws2, r, 1, label, font=bold_font if is_bold else normal_font)
        for ci, v in enumerate(vals, 2):
            _sc(ws2, r, ci, round(v, 1), font=calc_font, fmt=fmt)
        r += 1

    r += 1
    _sub_header(ws2, r, 1, "BALANCE SHEET (Selected Items)", len(headers))
    r += 1

    total_assets = [ev_entry]
    for y in range(1, yrs + 1):
        ta = rev[y] * 0.8 + nwc[y]  # simplified
        total_assets.append(ta)

    total_debt_arr = [sr_bal[i] + mz_bal[i] + pk_bal[i] for i in range(yrs + 1)]
    equity_arr = [equity]
    for y in range(1, yrs + 1):
        equity_arr.append(equity_arr[-1] + net_income[y])

    rows_bs = [
        ("Total Assets", total_assets, curr_fmt),
        ("Net Working Capital", model["nwc"], curr_fmt),
        ("Senior Debt", model["sr_bal"], curr_fmt),
        ("Mezzanine Debt", model["mz_bal"], curr_fmt),
        ("PIK Debt", model["pk_bal"], curr_fmt),
        ("Total Debt", total_debt_arr, curr_fmt),
        ("Total Equity", equity_arr, curr_fmt),
    ]

    for label, vals, fmt in rows_bs:
        is_bold = "Total" in label
        _sc(ws2, r, 1, label, font=bold_font if is_bold else normal_font)
        for ci, v in enumerate(vals, 2):
            _sc(ws2, r, ci, round(v, 1), font=calc_font, fmt=fmt)
        r += 1

    auto_width(ws2)
    ws2.column_dimensions["A"].width = 35

    # ===== Sheet 3: Debt Schedule =====
    ws3 = wb.create_sheet("Debt Schedule")
    ws3.sheet_properties.tabColor = GOLD
    _header_row(ws3, 1, headers)

    r = 2
    _sub_header(ws3, r, 1, "SENIOR SECURED DEBT", len(headers))
    r += 1

    sr_rows = [
        ("Opening Balance", sr_bal[:-1] + [None], curr_fmt),
        ("Interest Payment", model["sr_int"], curr_fmt),
        ("Mandatory Amortisation", model["sr_amort"], curr_fmt),
        ("Cash Sweep Applied", model["sweep"], curr_fmt),
        ("Closing Balance", sr_bal, curr_fmt),
    ]
    for label, vals, fmt in sr_rows:
        _sc(ws3, r, 1, label, font=bold_font if "Balance" in label else normal_font)
        for ci in range(2, 2 + len(yr_labels)):
            idx = ci - 2
            v = vals[idx] if idx < len(vals) and vals[idx] is not None else ""
            _sc(ws3, r, ci, round(v, 1) if isinstance(v, (int, float)) else v, font=calc_font, fmt=fmt)
        r += 1

    r += 1
    _sub_header(ws3, r, 1, "MEZZANINE DEBT", len(headers))
    r += 1

    mz_rows = [
        ("Opening Balance", mz_bal[:-1] + [None], curr_fmt),
        ("Interest Payment", model["mz_int"], curr_fmt),
        ("Closing Balance", mz_bal, curr_fmt),
    ]
    for label, vals, fmt in mz_rows:
        _sc(ws3, r, 1, label, font=bold_font if "Balance" in label else normal_font)
        for ci in range(2, 2 + len(yr_labels)):
            idx = ci - 2
            v = vals[idx] if idx < len(vals) and vals[idx] is not None else ""
            _sc(ws3, r, ci, round(v, 1) if isinstance(v, (int, float)) else v, font=calc_font, fmt=fmt)
        r += 1

    r += 1
    _sub_header(ws3, r, 1, "PIK DEBT (Non-Cash Interest Compounds)", len(headers))
    r += 1

    pk_rows = [
        ("Opening Balance", pk_bal[:-1] + [None], curr_fmt),
        ("PIK Interest (added to principal)", model["pk_int"], curr_fmt),
        ("Closing Balance", pk_bal, curr_fmt),
    ]
    for label, vals, fmt in pk_rows:
        _sc(ws3, r, 1, label, font=bold_font if "Balance" in label else normal_font)
        for ci in range(2, 2 + len(yr_labels)):
            idx = ci - 2
            v = vals[idx] if idx < len(vals) and vals[idx] is not None else ""
            _sc(ws3, r, ci, round(v, 1) if isinstance(v, (int, float)) else v, font=calc_font, fmt=fmt)
        r += 1

    r += 1
    _sub_header(ws3, r, 1, "TOTAL DEBT & COVENANT COMPLIANCE", len(headers))
    r += 1

    cov_rows = [
        ("Total Debt Outstanding", total_debt_arr, curr_fmt),
        ("EBITDA", model["ebitda"], curr_fmt),
        ("Leverage (Debt / EBITDA)", model["leverage"], mult_fmt),
        ("Max Leverage Covenant", [D["max_leverage"]] * (yrs + 1), mult_fmt),
        ("DSCR", model["dscr"], '0.00"x"'),
        ("Min DSCR Covenant", [D["min_dscr"]] * (yrs + 1), '0.00"x"'),
    ]
    for label, vals, fmt in cov_rows:
        is_bold = "Covenant" in label or "Total" in label
        _sc(ws3, r, 1, label, font=bold_font if is_bold else normal_font)
        for ci, v in enumerate(vals, 2):
            cell = _sc(ws3, r, ci, round(v, 2) if isinstance(v, (int, float)) else v, font=calc_font, fmt=fmt)
            # Highlight covenant breaches
            if "Leverage" in label and "Covenant" not in label and isinstance(v, (int, float)):
                if v > D["max_leverage"]:
                    cell.fill = PatternFill("solid", fgColor="FDE8E8")
                else:
                    cell.fill = PatternFill("solid", fgColor="E8F5E9")
            if "DSCR" in label and "Covenant" not in label and isinstance(v, (int, float)) and v > 0:
                if v < D["min_dscr"]:
                    cell.fill = PatternFill("solid", fgColor="FDE8E8")
                else:
                    cell.fill = PatternFill("solid", fgColor="E8F5E9")
        r += 1

    auto_width(ws3)
    ws3.column_dimensions["A"].width = 38

    # ===== Sheet 4: IRR & MOIC Sensitivity =====
    ws4 = wb.create_sheet("IRR & MOIC Sensitivity")
    ws4.sheet_properties.tabColor = "CC0000"

    def compute_irr_moic(entry_mult, exit_mult, hold):
        """Compute IRR and MOIC for given assumptions."""
        ev_in = D["ebitda_entry"] * entry_mult
        eq_in = ev_in * (1 - D["debt_pct"])

        # Project EBITDA at exit
        exit_ebitda = D["ebitda_entry"]
        for _ in range(hold):
            exit_ebitda *= (1 + D["rev_growth"])
        exit_ebitda *= D["ebitda_margin"] / (D["ebitda_entry"] / D["revenue_base"])

        ev_exit = exit_ebitda * exit_mult

        # Remaining debt at hold period
        # Use pre-computed if hold <= projection years
        if hold <= yrs:
            remaining_debt = sr_bal[hold] + mz_bal[hold] + pk_bal[hold]
        else:
            remaining_debt = sr_bal[-1] + mz_bal[-1] + pk_bal[-1]

        eq_out = max(ev_exit - remaining_debt, 0)
        moic = eq_out / max(eq_in, 1)

        if eq_out <= 0 or eq_in <= 0:
            irr = -1.0
        else:
            irr = (eq_out / eq_in) ** (1 / hold) - 1

        return round(irr, 4), round(moic, 2)

    r = 1
    for hold in D["hold_periods"]:
        _sc(ws4, r, 1, f"HOLD PERIOD: {hold} YEARS", font=Font(name="Arial", bold=True, size=12, color=GOLD))
        ws4.merge_cells(start_row=r, start_column=1, end_row=r, end_column=1 + len(D["exit_multiples"]))
        r += 1

        # IRR Table
        _sc(ws4, r, 1, "IRR", font=Font(name="Arial", bold=True, size=11, color=NAVY))
        r += 1
        _sc(ws4, r, 1, "Entry \\ Exit Multiple", font=bold_font)
        for j, em in enumerate(D["exit_multiples"]):
            _sc(ws4, r, 2 + j, f"{em}x", font=hdr_font, fill=hdr_fill)
        r += 1

        for entry_m in D["entry_multiples"]:
            _sc(ws4, r, 1, f"{entry_m}x", font=input_font)
            for j, exit_m in enumerate(D["exit_multiples"]):
                irr, _ = compute_irr_moic(entry_m, exit_m, hold)
                cell = _sc(ws4, r, 2 + j, irr, font=calc_font, fmt=pct_fmt)
                if irr >= 0.25:
                    cell.fill = PatternFill("solid", fgColor="E8F5E9")
                elif irr >= 0.15:
                    cell.fill = PatternFill("solid", fgColor="FFFDE7")
                elif irr >= 0:
                    cell.fill = PatternFill("solid", fgColor="FFF3E0")
                else:
                    cell.fill = PatternFill("solid", fgColor="FDE8E8")
            r += 1

        r += 1

        # MOIC Table
        _sc(ws4, r, 1, "MOIC", font=Font(name="Arial", bold=True, size=11, color=NAVY))
        r += 1
        _sc(ws4, r, 1, "Entry \\ Exit Multiple", font=bold_font)
        for j, em in enumerate(D["exit_multiples"]):
            _sc(ws4, r, 2 + j, f"{em}x", font=hdr_font, fill=hdr_fill)
        r += 1

        for entry_m in D["entry_multiples"]:
            _sc(ws4, r, 1, f"{entry_m}x", font=input_font)
            for j, exit_m in enumerate(D["exit_multiples"]):
                _, moic = compute_irr_moic(entry_m, exit_m, hold)
                cell = _sc(ws4, r, 2 + j, moic, font=calc_font, fmt='0.0"x"')
                if moic >= 3.0:
                    cell.fill = PatternFill("solid", fgColor="E8F5E9")
                elif moic >= 2.0:
                    cell.fill = PatternFill("solid", fgColor="FFFDE7")
                elif moic >= 1.0:
                    cell.fill = PatternFill("solid", fgColor="FFF3E0")
                else:
                    cell.fill = PatternFill("solid", fgColor="FDE8E8")
            r += 1

        r += 2

    auto_width(ws4)
    ws4.column_dimensions["A"].width = 22

    # ===== Sheet 5: Key Outputs =====
    ws5 = wb.create_sheet("Key Outputs")
    ws5.sheet_properties.tabColor = NAVY

    r = 1
    _sc(ws5, r, 1, "LBO KEY OUTPUTS", font=Font(name="Arial", bold=True, size=14, color=GOLD))
    r += 2

    irr_base, moic_base = compute_irr_moic(D["entry_multiple"], 9.0, 5)
    irr_bull, moic_bull = compute_irr_moic(D["entry_multiple"], 10.0, 5)
    irr_bear, moic_bear = compute_irr_moic(D["entry_multiple"], 8.0, 5)

    outputs = [
        ("ENTRY", None, True),
        ("Enterprise Value at Entry", ev_entry, curr_fmt),
        ("Entry Multiple", D["entry_multiple"], mult_fmt),
        ("Sponsor Equity", equity, curr_fmt),
        ("Total Debt at Entry", total_debt, curr_fmt),
        ("Entry Leverage", total_debt / D["ebitda_entry"], mult_fmt),
        ("", None),
        ("EXIT (5-Year Hold, 9x Exit)", None, True),
        ("Exit EBITDA (Yr 5)", round(ebitda[5], 1), curr_fmt),
        ("Exit EV (9x)", round(ebitda[5] * 9, 1), curr_fmt),
        ("Remaining Debt at Exit", round(total_debt_arr[5], 1), curr_fmt),
        ("Equity Value at Exit", round(ebitda[5] * 9 - total_debt_arr[5], 1), curr_fmt),
        ("", None),
        ("RETURNS — BASE CASE (8x entry / 9x exit / 5yr)", None, True),
        ("IRR", irr_base, pct_fmt),
        ("MOIC", moic_base, mult_fmt),
        ("", None),
        ("RETURNS — BULL CASE (8x entry / 10x exit / 5yr)", None, True),
        ("IRR", irr_bull, pct_fmt),
        ("MOIC", moic_bull, mult_fmt),
        ("", None),
        ("RETURNS — BEAR CASE (8x entry / 8x exit / 5yr)", None, True),
        ("IRR", irr_bear, pct_fmt),
        ("MOIC", moic_bear, mult_fmt),
        ("", None),
        ("OPTIMAL EXIT ANALYSIS", None, True),
        ("Recommended Hold Period", "5 years — balances IRR maximisation with leverage risk reduction"),
        ("Deleveraging by Year 5", round((1 - total_debt_arr[5]/total_debt) * 100, 1)),
        ("Year 5 Leverage", round(leverage_arr[5], 2)),
    ]

    for item in outputs:
        label = item[0]
        val = item[1] if len(item) > 1 else None
        is_section = len(item) > 2 and item[2] is True
        fmt = item[2] if len(item) > 2 and not isinstance(item[2], bool) else None

        _sc(ws5, r, 1, label, font=Font(name="Arial", bold=True, size=11, color=GOLD) if is_section else bold_font)
        if is_section:
            ws5.cell(row=r, column=1).fill = PatternFill("solid", fgColor=NAVY)
            ws5.cell(row=r, column=2).fill = PatternFill("solid", fgColor=NAVY)
        if val is not None:
            cell = _sc(ws5, r, 2, val, font=calc_font, fmt=fmt)
        r += 1

    ws5.column_dimensions["A"].width = 48
    ws5.column_dimensions["B"].width = 22

    # ===== Save =====
    wb.save(output_path)
    print(f"[OK] LBO Model saved → {output_path}")


# ========================== MAIN ===========================================

def main():
    print("=" * 65)
    print("  LBO Model — Asia Consumer Sector")
    print("=" * 65)

    D = DEAL
    ev = D["ebitda_entry"] * D["entry_multiple"]
    print(f"\n  Target:    {D['target_name']}")
    print(f"  EBITDA:    ₹{D['ebitda_entry']} Cr")
    print(f"  Entry EV:  ₹{ev:,.0f} Cr ({D['entry_multiple']}x EBITDA)")
    print(f"  Structure: {int(D['debt_pct']*100)}/{int((1-D['debt_pct'])*100)} Debt/Equity")
    print(f"  Debt:      ₹{ev * D['debt_pct']:,.0f} Cr (Senior + Mezz + PIK)")
    print(f"  Equity:    ₹{ev * (1-D['debt_pct']):,.0f} Cr")

    out_path = os.path.join(os.path.dirname(__file__), "LBO_Model_Asia_Consumer.xlsx")
    print(f"\n  Building {D['projection_yrs']}-year model ...")
    build_lbo_model(out_path)

    print("\n  Sheets generated:")
    print("    1. Deal Summary — entry valuation, capital structure, assumptions")
    print("    2. Three-Statement Model — IS, CF, BS over 7 years")
    print("    3. Debt Schedule — Senior/Mezz/PIK with covenant tracking")
    print("    4. IRR & MOIC Sensitivity — 3×4 matrix at 3/5/7-year holds")
    print("    5. Key Outputs — returns summary + optimal exit analysis")
    print("=" * 65)


if __name__ == "__main__":
    main()
