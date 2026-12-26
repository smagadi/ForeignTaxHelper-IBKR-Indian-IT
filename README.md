# ForeignTaxHelper

A tax-report helper for Interactive Brokers account holders. It processes IBKR
Activity Statement CSV files to calculate foreign stock gains/losses and
dividend income, including SBI TT exchange rates, for Income Tax reporting.

The generated Excel report includes:

- Summary by financial year
- Lot-by-lot realized stock gains and losses
- Dividends and withholding tax

## Download and add your IBKR Activity Statement

1. Sign in to your Interactive Brokers account.
2. Open **Reports**.
3. Select **Activity** or **Activity Statements**.
4. Choose the required tax year or date range.
5. Set the format to **CSV** and download the Activity Statement.
6. Repeat for each required year.
7. Copy the downloaded CSV files into this project folder:

   ```text
   inputs/
   ```

8. Keep the CSV filenames meaningful, for example:

   ```text
   inputs/Activity Statement 2024.csv
   inputs/Activity Statement 2025.csv
   ```

Do not rename the CSV columns or remove the IBKR section headers. The files
must remain in CSV format. Do not place the generated workbook or personal
Activity Statements in the source-controlled Git repository.

## SBI TT exchange rates

The report converts USD and EUR transaction values to INR using SBI TT buying
rates.

At runtime, the program:

1. Downloads the latest SBI USD TT buying-rate archive from the public
   `sbi-fx-ratekeeper` repository.
2. Saves a local copy as `inputs/sbi_usd_cache.csv`.
3. Uses `inputs/sbi_tt_overrides.csv` to replace or supplement the downloaded
   rates.
4. If the download fails, falls back to the cached or overridden rates.

The override file contains date and USD-to-INR TT buying-rate columns. The
script accepts both `date,usd_inr_tt_buy` and `Date,TT_Buy_Rate` formats.
Override values are applied by exact date.

EUR transactions are converted to USD using the EUR.USD rates found in the
IBKR Activity Statement Forex trades before the INR/SBI rate is applied.

```bash
python3 -m venv .venv && source .venv/bin/activate
pip install -e ".[dev]"
pytest
```
