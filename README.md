# ForeignTaxHelper

A tax-report helper for Interactive Brokers account holders. It processes IBKR
Activity Statement CSV files to calculate foreign stock gains/losses and
dividend income, including SBI TT exchange rates, for Income Tax reporting.

The generated Excel report includes:

- Summary by financial year
- Lot-by-lot realized stock gains and losses
- Dividends and withholding tax

```bash
python3 -m venv .venv && source .venv/bin/activate
pip install -e ".[dev]"
pytest
```
