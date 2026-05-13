# Leveraged Buyout (LBO) Model — Asia Consumer Sector

A fully integrated LBO model for a hypothetical acquisition of a mid-market Asian consumer goods company with **₹800 crore EBITDA**, modelling a **60/40 debt-to-equity** capital structure across senior secured, mezzanine, and PIK debt tranches.

## Model Architecture

### Three-Statement Model
- **Income Statement** — Revenue → EBITDA → EBIT → Net Income with interest expense across three debt tranches
- **Cash Flow Statement** — Levered FCF computation, debt service waterfall, cash sweep mechanics
- **Balance Sheet** — Total assets, NWC, debt balances by tranche, equity build-up

### Debt Schedule
- **Senior Secured** — 8.5% cash interest, 5% annual mandatory amortisation, 50% cash sweep
- **Mezzanine** — 12.0% cash interest, bullet maturity
- **PIK Toggle** — 14.0% interest compounding to principal (non-cash)

### Covenant Compliance
- **Minimum DSCR** (1.20x) tracked annually with red/green conditional formatting
- **Maximum Leverage** (5.0x Debt/EBITDA) with breach highlighting

### IRR & MOIC Sensitivity
- **3 × 4 matrix** spanning:
  - Entry multiples: 7x, 8x, 9x
  - Exit multiples: 8x, 9x, 10x, 11x
- Computed at **3, 5, and 7-year** hold periods
- Heat-mapped: green (≥25% IRR), yellow (15-25%), orange (0-15%), red (negative)

## Excel Output Sheets

| Sheet | Description |
|-------|-------------|
| Deal Summary | Entry valuation, capital structure, debt terms, covenants |
| Three-Statement Model | Full IS / CF / BS projections over 7 years |
| Debt Schedule | Tranche-level balances, interest, amortisation, covenant tracking |
| IRR & MOIC Sensitivity | 3×4 return matrices at three hold periods |
| Key Outputs | Returns summary with optimal exit timing analysis |

## Deal Parameters

| Parameter | Value |
|-----------|-------|
| Target | AsiaConsumer Holdings Ltd. |
| LTM EBITDA | ₹800 Crore |
| Entry Multiple | 8.0x EV/EBITDA |
| Enterprise Value | ₹6,400 Crore |
| Debt / Equity | 60% / 40% |
| Senior Debt | ₹2,112 Cr (55% of debt) |
| Mezzanine | ₹1,152 Cr (30% of debt) |
| PIK | ₹576 Cr (15% of debt) |
| Sponsor Equity | ₹2,560 Cr |

## Installation

```bash
pip install openpyxl
```

## Usage

```bash
python lbo_model.py
```

Generates `LBO_Model_Asia_Consumer.xlsx` in the project directory.

## IB Formatting Standards

The Excel output follows investment banking colour conventions:
- **Blue text** — hardcoded inputs / assumptions
- **Black text** — calculated values / formulas
- **Green text** — cross-sheet references
- **Green cells** — covenant compliance / strong returns
- **Red cells** — covenant breach / negative returns

## Tech Stack

- **Python 3.10+**
- **openpyxl** — Excel workbook generation with professional IB formatting

## Author

Atharva Bhardwaj — [LinkedIn](https://linkedin.com/in/atharva) | [GitHub](https://github.com/atharva)

## License

MIT
