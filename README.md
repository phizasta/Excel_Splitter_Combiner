## Financial tracking spreadsheet (IS / BS / Cash Flow + ratios)

This repo includes a generated Excel template you can use to track your company’s financials:

- **Income Statement**
- **Balance Sheet**
- **Cash Flow Statement (indirect method)**
- **Key Ratios** dashboard

### Files

- `Financial_Tracking_Template.xlsx`: the spreadsheet template (generated)
- `generate_financial_template.py`: script that generates the template
- `requirements.txt`: Python dependency for the generator

### How to generate / regenerate the spreadsheet

```bash
python3 -m pip install --user -r requirements.txt
python3 generate_financial_template.py
```

This will write `Financial_Tracking_Template.xlsx` into the repo root.

### How to use the spreadsheet

1. Open `Financial_Tracking_Template.xlsx`
2. Go to **Inputs**
3. Enter values **only in yellow cells**

The other sheets update automatically:

- **Income Statement**: builds revenue → net income
- **Cash Flow**: indirect cash flow from net income + non-cash + working capital + investing + financing
- **Balance Sheet**: rolls forward AR/Inventory/AP/PPE/Debt/Equity; cash links from the cash flow
- **Ratios**: common profitability/liquidity/leverage/return ratios

### Sign conventions (important)

On the **Inputs** sheet:

- **Capex**: enter as a **positive** number (it’s treated as a cash outflow)
- **Dividends**: enter as a **positive** number (it’s treated as a cash outflow)
- **Debt issued/(repaid)**: **positive** = issued, **negative** = repaid
- **Change in AR / Inventory**: **positive** = increase (cash use), **negative** = decrease (cash source)
- **Change in AP**: **positive** = increase (cash source), **negative** = decrease (cash use)

